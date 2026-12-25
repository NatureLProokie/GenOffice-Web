/// Knowledge-base channel: the reader's starred files (the star corpus) as
/// AI can search and read, so an answer can cite the folder and file it came
/// from. The pure-Node half lives here; callers inject the starred list and
/// full-text search so the same logic runs under Electron, the web bridge or a
/// standalone Node service.
///
/// Why search filters in JS rather than in SQLite: the FTS index's path column
/// stores tokenized FOLDER names (see store.ts upsert), not real paths, so a
/// `path IN (...)` cannot express "within the starred set". Starred corpora
/// are small (a reader's hand-picked files), and the indexed whole is local,
/// so fetching a bounded page and filtering by real path is the cheap,
/// correct filter.

import { statSync } from 'node:fs'
import { basename, dirname } from 'node:path'
import { parseFileToText } from '@genoffice/file-parse'
import {
  type ApiContext,
  API_METHODS,
  ApiError,
  type KbCreateFormat,
  type KbCreateRequest,
  type KbFile,
  type KbReadPage,
  type KbSearchHit,
} from '@genoffice/api-contract'
import type { BackendCore } from './core'

export type { KbCreateFormat, KbCreateRequest, KbFile, KbReadPage, KbSearchHit }

/** characters of parsed text one read_knowledge_file page returns (aligned
 *  with the chat-attachment reader, files-skill.ts, so models meet one paging
 *  convention everywhere) */
export const KB_READ_CHUNK_CHARS = 24_000

/** byte cap per corpus file, aligned with the chat-attachment reader's
 *  ATTACHMENT_MAX_BYTES: a larger file is refused before parse rather than
 *  parsed and held in the text cache */
export const KB_READ_MAX_BYTES = 50 * 1024 * 1024

/** query cap, same as the home search box */
const KB_QUERY_MAX_CHARS = 200

/** how many indexed hits to fetch before filtering to the starred set */
const KB_SEARCH_POOL = 200

/** text extraction cache, keyed by path, invalidated by mtime+size */
const kbTextCache = new Map<string, { stamp: string; text: string }>()
const KB_TEXT_CACHE_MAX = 8

/** the corpus: every starred file that still exists on disk */
export function listKnowledgeFiles(starredPaths: readonly string[]): KbFile[] {
  const out: KbFile[] = []
  for (const path of starredPaths) {
    try {
      const stat = statSync(path)
      if (!stat.isFile()) continue
      const folderPath = dirname(path)
      out.push({
        path,
        folder: basename(folderPath),
        folderPath,
        name: basename(path),
        ext: basename(path)
          .replace(/^[^.]*./, '')
          .toLowerCase(),
        sizeBytes: stat.size,
      })
    } catch {
      // a starred path can outlive its file (r158 keeps the dimmed row in the
      // home UI); for the corpus it simply drops out
    }
  }
  return out
}

/** fetch + filter + trim one search page; pure so it is unit-testable */
export function searchKnowledgeBase(
  search: (
    q: string,
    limit: number,
  ) => ReadonlyArray<{ path: string; name: string; ext: string; snippetText?: string }>,
  query: string,
  starredPaths: readonly string[],
  limit: number,
): KbSearchHit[] {
  const q = query.trim().slice(0, KB_QUERY_MAX_CHARS)
  if (!q) return []
  const starred = new Set(starredPaths)
  const pool = search(q, KB_SEARCH_POOL)
  const seen = new Set<string>()
  const out: KbSearchHit[] = []
  for (const hit of pool) {
    if (!starred.has(hit.path) || seen.has(hit.path)) continue
    seen.add(hit.path)
    out.push({
      path: hit.path,
      name: hit.name,
      ext: hit.ext,
      folder: basename(dirname(hit.path)),
      snippet: hit.snippetText ?? '',
    })
    if (out.length >= limit) break
  }
  return out
}

/** parsed text of one corpus file; throws with a plain message the panel can
 *  show — shell main has no i18n channel of its own (unlike the docs
 *  attachment reader, whose errors carry locale strings and a larger budget) */
export async function readKnowledgeFileText(filePath: string): Promise<string> {
  const stat = statSync(filePath)
  const stamp = `${stat.mtimeMs}:${stat.size}`
  const cached = kbTextCache.get(filePath)
  if (cached && cached.stamp === stamp) return cached.text
  if (stat.size > KB_READ_MAX_BYTES) {
    throw new Error(
      `file too large to read (${Math.round(stat.size / 1024 / 1024)}MB, cap ${KB_READ_MAX_BYTES / 1024 / 1024}MB)`,
    )
  }
  const parsed = await parseFileToText(filePath, { pdfPageMarkers: true })
  if (!parsed.ok || parsed.kind !== 'text' || parsed.text == null) {
    throw new Error(parsed.error ?? 'unreadable file')
  }
  kbTextCache.set(filePath, { stamp, text: parsed.text })
  if (kbTextCache.size > KB_TEXT_CACHE_MAX) {
    const oldest = kbTextCache.keys().next().value
    if (oldest) kbTextCache.delete(oldest)
  }
  return parsed.text
}

export async function readKnowledgeFilePage(filePath: string, offset: number): Promise<KbReadPage> {
  const text = await readKnowledgeFileText(filePath)
  const start = Number.isFinite(offset) ? Math.max(0, Math.floor(offset)) : 0
  if (start >= text.length) return { text: '', totalChars: text.length, offset: start }
  const chunk = text.slice(start, start + KB_READ_CHUNK_CHARS)
  return {
    text: start > 0 && !chunk.startsWith('[Page ') ? pageMarkerBefore(text, start) + chunk : chunk,
    totalChars: text.length,
    offset: start,
  }
}

// a chunk that starts inside a PDF page still says which page it is on
function pageMarkerBefore(text: string, start: number): string {
  const at = text.lastIndexOf('\n\n[Page ', start)
  const from = at >= 0 ? at + 2 : text.startsWith('[Page ') ? 0 : -1
  if (from < 0) return ''
  const marker = /^\[Page \d+\]/.exec(text.slice(from, from + 24))
  return marker ? `${marker[0]}\n` : ''
}

// ---- create_document: the ask panel's one write path ----

/** keep in step with CREATE_DOCUMENT_MAX_CHARS in agent-core */
export const KB_CREATE_MAX_CHARS = 2_000_000

/** validate the renderer's payload; throws a plain message for the panel */
export function parseKbCreateRequest(raw: unknown): KbCreateRequest {
  const req = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  const format = req.format
  if (format !== 'md' && format !== 'docx') throw new Error('format must be "md" or "docx"')
  const content = typeof req.content === 'string' ? req.content : ''
  if (!content.trim()) throw new Error('content must not be empty')
  if (content.length > KB_CREATE_MAX_CHARS) throw new Error('content is too long')
  return { title: typeof req.title === 'string' ? req.title : '', format, content }
}

export interface KbCreateDeps {
  /** folder new files land in */
  dir: () => string
  /** `${sanitized title}${ext}` → first free absolute path in dir */
  uniquePath: (dir: string, fileName: string) => string
  sanitizeBase: (title: string) => string
  writeText: (path: string, text: string) => Promise<void>
  /** markdown → .docx at `out` (the bundled CLI) */
  markdownToDocx: (markdown: string, out: string) => Promise<void>
  recordRecent: (path: string) => void
}

export async function createKnowledgeDocument(
  deps: KbCreateDeps,
  req: KbCreateRequest,
): Promise<{ path: string }> {
  const path = deps.uniquePath(deps.dir(), `${deps.sanitizeBase(req.title)}.${req.format}`)
  if (req.format === 'md') await deps.writeText(path, req.content)
  else await deps.markdownToDocx(req.content, path)
  deps.recordRecent(path)
  return { path }
}

export interface KnowledgeBaseServiceDeps {
  starredPaths: () => readonly string[]
  search: (
    q: string,
    limit: number,
  ) => ReadonlyArray<{ path: string; name: string; ext: string; snippetText?: string }>
  createDocument?: KbCreateDeps
  /** Grant a starred file to the current renderer's attachment reader. */
  grantMention?: (context: ApiContext, path: string) => boolean
}

/** register the knowledge-base methods on a backend core */
export function registerKnowledgeBase(core: BackendCore, deps: KnowledgeBaseServiceDeps): void {
  core.register(API_METHODS.kbGrantMention, (raw, context) => {
    if (typeof raw !== 'string' || raw.length > 4096 || !raw) return false
    if (
      (context.transport === 'electron' && typeof context.senderId !== 'number') ||
      (context.transport === 'web' && !context.sessionId && typeof context.senderId !== 'number') ||
      context.transport === 'direct'
    )
      return false
    if (!deps.starredPaths().includes(raw)) return false
    return deps.grantMention?.(context, raw) ?? false
  })
  core.register(API_METHODS.kbList, () => listKnowledgeFiles(deps.starredPaths()))

  core.register(API_METHODS.kbSearch, (raw) => {
    const query = (raw && typeof raw === 'object' ? raw : {}) as { q?: unknown; limit?: unknown }
    const q = typeof query.q === 'string' ? query.q : ''
    const limitRaw = Number(query.limit)
    const limit = Number.isFinite(limitRaw) ? Math.max(1, Math.floor(limitRaw)) : 8
    if (!q.trim()) return []
    return searchKnowledgeBase(deps.search, q, deps.starredPaths(), Math.min(limit, 20))
  })

  core.register(API_METHODS.kbRead, async (raw) => {
    const req = (raw && typeof raw === 'object' ? raw : {}) as {
      path?: unknown
      offset?: unknown
    }
    const path = typeof req.path === 'string' ? req.path : ''
    const offsetRaw = Number(req.offset)
    const offset = Number.isFinite(offsetRaw) ? Math.floor(offsetRaw) : 0
    if (!path || !deps.starredPaths().includes(path)) {
      throw new ApiError('permission-denied', 'path is not in the knowledge base')
    }
    return readKnowledgeFilePage(path, offset)
  })

  const createDocument = deps.createDocument
  if (createDocument) {
    core.register(API_METHODS.kbCreateDocument, async (raw) =>
      createKnowledgeDocument(createDocument, parseKbCreateRequest(raw)),
    )
  }
}
