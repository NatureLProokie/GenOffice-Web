import { mkdir, readFile, stat, writeFile } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import { basename, extname, join } from 'node:path'
import { parseFileToText } from '@genoffice/file-parse'
import { isBesideDocument } from '@genoffice/electron-utils/path-grants'
import type { ApiContext } from '@genoffice/api-contract'
import type { BackendCore } from './core'

const MAX_ATTACHMENT_BYTES = 50 * 1024 * 1024
const MAX_ATTACHMENT_IMAGE_BYTES = 5 * 1024 * 1024
const TEXT_EXTENSIONS = new Set([
  'txt', 'md', 'markdown', 'csv', 'tsv', 'json', 'yaml', 'yml', 'xml', 'html', 'htm', 'log',
  'js', 'ts', 'tsx', 'jsx', 'py', 'java', 'c', 'h', 'cpp', 'go', 'rs', 'rb', 'sh', 'sql', 'css',
])
const IMAGE_EXTENSIONS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])
const ATTACHMENT_EXTENSIONS = new Set([
  ...TEXT_EXTENSIONS,
  'doc', 'docx', 'pdf', 'pptx', 'ppt', 'xlsx', 'xlsm', 'xls',
  ...IMAGE_EXTENSIONS,
])
const IMAGE_MIMES: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp',
}

interface AttachmentMeta {
  path: string
  name: string
  ext: string
  sizeBytes: number
}

interface AttachmentServiceOptions {
  userDataDir: string
  activePath?: (context: ApiContext) => string | undefined
  canReadPath?: (context: ApiContext, filePath: string) => boolean
}

function stateKey(context: ApiContext): string | null {
  if (typeof context.sessionId === 'string' && context.sessionId) return 'session:' + context.sessionId
  if (typeof context.senderId === 'number') return context.transport + ':' + context.senderId
  return null
}

export function registerSlidesAttachmentsService(
  core: BackendCore,
  options: AttachmentServiceOptions,
): void {
  const grants = new Map<string, Set<string>>()
  const textCache = new Map<string, { stamp: string; text: string }>()
  const pastedDir = join(options.userDataDir, 'slides-pasted')

  const stateGrants = (context: ApiContext): Set<string> => {
    const key = stateKey(context)
    if (!key) return new Set()
    let allowed = grants.get(key)
    if (!allowed) {
      allowed = new Set()
      grants.set(key, allowed)
      context.signal?.addEventListener('abort', () => grants.delete(key), { once: true })
    }
    return allowed
  }

  const canRead = (context: ApiContext, path: string): boolean =>
    !context.signal?.aborted && (stateGrants(context).has(path) ||
      options.canReadPath?.(context, path) === true ||
      isBesideDocument(options.activePath?.(context), path))

  const attachmentMeta = async (
    path: string,
  ): Promise<{ meta?: AttachmentMeta; error?: string }> => {
    const name = basename(path)
    const ext = extname(name).slice(1).toLowerCase()
    if (!ATTACHMENT_EXTENSIONS.has(ext)) return { error: name + ': unsupported file type' }
    try {
      const info = await stat(path)
      if (!info.isFile()) return { error: name + ': not a file' }
      if (info.size > MAX_ATTACHMENT_BYTES) return { error: name + ': file exceeds 50 MB' }
      if (IMAGE_EXTENSIONS.has(ext) && info.size > MAX_ATTACHMENT_IMAGE_BYTES) {
        return { error: name + ': image exceeds 5 MB' }
      }
      return { meta: { path, name, ext, sizeBytes: info.size } }
    } catch {
      return { error: name + ': unreadable file' }
    }
  }

  const collect = async (paths: string[]) => {
    const accepted: AttachmentMeta[] = []
    const rejected: string[] = []
    for (const path of paths) {
      const result = await attachmentMeta(path)
      if (result.meta) accepted.push(result.meta)
      else if (result.error) rejected.push(result.error)
    }
    return { accepted, rejected }
  }

  core.register('slides:files-pick', async (_params, context) => {
    if (!context.dialog) return null
    const selection = await context.dialog.showOpenDialog({
      title: 'Add attachment',
      properties: ['openFile', 'multiSelections'],
      filters: [
        { name: 'Supported files', extensions: [...ATTACHMENT_EXTENSIONS] },
        { name: 'All files', extensions: ['*'] },
      ],
    })
    if (selection.canceled || selection.filePaths.length === 0) return null
    const allowed = stateGrants(context)
    for (const path of selection.filePaths) allowed.add(path)
    return collect(selection.filePaths)
  })

  core.register('slides:files-add', async (params, context) => {
    const paths = Array.isArray(params) ? params.filter((path): path is string => typeof path === 'string') : []
    const acceptedPaths: string[] = []
    const rejected: string[] = []
    for (const path of paths) {
      if (!canRead(context, path)) rejected.push(basename(path) + ': path not granted to this view')
      else acceptedPaths.push(path)
    }
    const result = await collect(acceptedPaths)
    return { accepted: result.accepted, rejected: [...rejected, ...result.rejected] }
  })

  core.register('slides:files-add-pasted-image', async (params, context) => {
    const values = Array.isArray(params) ? params : [params]
    const ext = typeof values[1] === 'string' ? values[1].toLowerCase() : ''
    const input = values[0]
    const bytes =
      input instanceof ArrayBuffer
        ? new Uint8Array(input)
        : ArrayBuffer.isView(input)
          ? new Uint8Array(input.buffer, input.byteOffset, input.byteLength)
          : null
    if (!IMAGE_EXTENSIONS.has(ext) || !bytes?.byteLength) {
      return { accepted: [], rejected: ['The pasted item is not a supported image.'] }
    }
    if (bytes.byteLength > MAX_ATTACHMENT_IMAGE_BYTES) {
      return { accepted: [], rejected: ['The pasted image exceeds 5 MB.'] }
    }
    await mkdir(pastedDir, { recursive: true })
    const path = join(pastedDir, 'pasted-' + Date.now() + '-' + randomUUID() + '.' + ext)
    await writeFile(path, bytes)
    stateGrants(context).add(path)
    return collect([path])
  })

  core.register('slides:files-read', async (params, context) => {
    const values = Array.isArray(params) ? params : [params]
    const path = values[0]
    const offset = values[1]
    const maxChars = values[2]
    if (typeof path !== 'string' || !canRead(context, path)) {
      return { ok: false, error: 'slides: path not granted to this view' }
    }
    const ext = extname(path).slice(1).toLowerCase()
    const name = basename(path)
    if (!ATTACHMENT_EXTENSIONS.has(ext)) return { ok: false, error: 'Unsupported file type: ' + ext }
    if (IMAGE_EXTENSIONS.has(ext)) return { ok: false, error: 'Image attachments have no text content.' }
    try {
      const info = await stat(path)
      if (!info.isFile() || info.size > MAX_ATTACHMENT_BYTES) {
        return { ok: false, error: 'Attachment exceeds the supported file size.' }
      }
      const stamp = String(info.mtimeMs) + ':' + info.size
      let text = textCache.get(path)?.stamp === stamp ? textCache.get(path)!.text : null
      if (text === null) {
        const parsed = await parseFileToText(path)
        if (!parsed.ok || parsed.kind !== 'text' || parsed.text == null) {
          return { ok: false, error: parsed.error ?? 'Could not extract text from the file.' }
        }
        text = parsed.text
        textCache.set(path, { stamp, text })
        if (textCache.size > 8) {
          const oldest = textCache.keys().next().value
          if (oldest) textCache.delete(oldest)
        }
      }
      const start = typeof offset === 'number' ? Math.max(0, Math.floor(offset) || 0) : 0
      const size = typeof maxChars === 'number' ? Math.min(Math.max(1, Math.floor(maxChars) || 1), 48_000) : 48_000
      return { ok: true, name, totalChars: text.length, offset: start, text: text.slice(start, start + size) }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('slides:files-read-image', async (params, context) => {
    const path = typeof params === 'string' ? params : ''
    if (!path || !canRead(context, path)) return { ok: false, error: 'slides: path not granted to this view' }
    const name = basename(path)
    const ext = extname(name).slice(1).toLowerCase()
    const mime = IMAGE_MIMES[ext]
    if (!mime) return { ok: false, error: name + ': not a supported image' }
    try {
      const info = await stat(path)
      if (!info.isFile() || info.size > MAX_ATTACHMENT_IMAGE_BYTES) {
        return { ok: false, error: name + ': image exceeds 5 MB' }
      }
      return { ok: true, base64: (await readFile(path)).toString('base64'), mime }
    } catch {
      return { ok: false, error: name + ': unreadable file' }
    }
  })
}
