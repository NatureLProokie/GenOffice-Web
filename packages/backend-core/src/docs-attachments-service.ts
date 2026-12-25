import { randomUUID } from 'node:crypto'
import { mkdir, readFile, readdir, stat, unlink, writeFile } from 'node:fs/promises'
import { basename, extname, join } from 'node:path'
import { tmpdir } from 'node:os'
import { ATTACHMENT_IMAGE_EXTS, type AttachmentMeta } from '@genoffice/api-contract'
import { parseFileToText } from '@genoffice/file-parse'
import type { ApiContext } from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { rendererStateKey } from './renderer-state-key'

const MAX_ATTACHMENT_BYTES = 50 * 1024 * 1024
const MAX_ATTACHMENT_IMAGE_BYTES = 5 * 1024 * 1024
const TEXT_EXTENSIONS = new Set([
  'txt', 'md', 'markdown', 'csv', 'tsv', 'json', 'yaml', 'yml', 'xml', 'html', 'htm', 'log',
  'js', 'ts', 'tsx', 'jsx', 'py', 'java', 'c', 'h', 'cpp', 'go', 'rs', 'rb', 'sh', 'sql', 'css',
])
const ATTACHMENT_EXTENSIONS = new Set([
  ...TEXT_EXTENSIONS,
  'doc', 'docx', 'pdf', 'pptx', 'ppt', 'xlsx', 'xlsm', 'xls',
  ...ATTACHMENT_IMAGE_EXTS,
])
const IMAGE_MIMES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
}

export interface DocsAttachmentMessages {
  dialogTitle: string
  supportedFiles: string
  allFiles: string
  unsupportedExtension(ext: string): string
  notFile: string
  tooLarge(mb: number): string
  imageTooLarge: string
  unreadable: string
  fileTooLarge: string
  parseFailed: string
  imageNoText: string
  notImage: string
}

export interface DocsAttachmentsServiceOptions {
  channelPrefix?: 'html:' | 'sheets:'
  tempDir?: string
  canReadPath?: (context: ApiContext, filePath: string) => boolean
  onPathsGranted?: (context: ApiContext, filePaths: string[]) => void
  messages?: () => DocsAttachmentMessages
}

function defaultMessages(): DocsAttachmentMessages {
  return {
    dialogTitle: 'Add Attachments',
    supportedFiles: 'Supported Files',
    allFiles: 'All Files',
    unsupportedExtension: (ext) => `.${ext} files are not supported`,
    notFile: 'not a file',
    tooLarge: (mb) => `exceeds the ${mb}MB limit`,
    imageTooLarge: 'image exceeds the 5MB limit',
    unreadable: 'cannot be read',
    fileTooLarge: 'File exceeds the size limit',
    parseFailed: 'Failed to parse file',
    imageNoText: 'Image attachments have no text; the image is sent along with the user message',
    notImage: 'not a supported image type',
  }
}

export function registerDocsAttachmentsService(
  core: BackendCore,
  options: DocsAttachmentsServiceOptions,
): void {
  const grants = new Map<string, Set<string>>()
  const textCache = new Map<string, { stamp: string; text: string }>()
  const pastedDirectory = join(options.tempDir ?? tmpdir(), 'genoffice-pasted')
  let pastedDirectoryPruned = false
  const messages = () => options.messages?.() ?? defaultMessages()
  const channels = options.channelPrefix === 'html:'
    ? { pick: 'html:files-pick', add: 'html:files-add', pasted: 'html:files-add-pasted-image', read: 'html:files-read', image: 'html:files-read-image' } as const
    : options.channelPrefix === 'sheets:'
      ? { pick: 'sheets:files-pick', add: 'sheets:files-add', pasted: 'sheets:files-add-pasted-image', read: 'sheets:files-read', image: 'sheets:files-read-image' } as const
      : { pick: 'files:pick', add: 'files:add', pasted: 'files:add-pasted-image', read: 'files:read', image: 'files:read-image' } as const

  const stateGrants = (context: ApiContext): Set<string> => {
    const key = rendererStateKey(context)
    if (!key) return new Set()
    let allowed = grants.get(key)
    if (!allowed) {
      allowed = new Set()
      grants.set(key, allowed)
      context.signal?.addEventListener('abort', () => grants.delete(key), { once: true })
    }
    return allowed
  }

  const canRead = (context: ApiContext, filePath: string): boolean =>
    !context.signal?.aborted &&
    (stateGrants(context).has(filePath) || options.canReadPath?.(context, filePath) === true)

  const grantPaths = (context: ApiContext, paths: string[]): void => {
    if (context.signal?.aborted) return
    const allowed = stateGrants(context)
    for (const filePath of paths) allowed.add(filePath)
    options.onPathsGranted?.(context, paths)
  }

  const attachmentMeta = async (filePath: string) => {
    const name = basename(filePath)
    const ext = extname(name).slice(1).toLowerCase()
    const text = messages()
    if (!ATTACHMENT_EXTENSIONS.has(ext)) {
      return { error: `${name}: ${text.unsupportedExtension(ext)}` }
    }
    try {
      const info = await stat(filePath)
      if (!info.isFile()) return { error: `${name}: ${text.notFile}` }
      if (info.size > MAX_ATTACHMENT_BYTES) {
        return { error: `${name}: ${text.tooLarge(Math.round(MAX_ATTACHMENT_BYTES / 1024 / 1024))}` }
      }
      if (ATTACHMENT_IMAGE_EXTS.has(ext) && info.size > MAX_ATTACHMENT_IMAGE_BYTES) {
        return { error: `${name}: ${text.imageTooLarge}` }
      }
      return { meta: { path: filePath, name, ext, sizeBytes: info.size } satisfies AttachmentMeta }
    } catch {
      return { error: `${name}: ${text.unreadable}` }
    }
  }

  const collect = async (paths: string[]) => {
    const accepted: AttachmentMeta[] = []
    const rejected: string[] = []
    for (const filePath of paths) {
      const result = await attachmentMeta(filePath)
      if (result.meta) accepted.push(result.meta)
      else if (result.error) rejected.push(result.error)
    }
    return { accepted, rejected }
  }

  core.register(channels.pick, async (_params, context) => {
    if (!context.dialog) return null
    const text = messages()
    const selection = await context.dialog.showOpenDialog({
      title: text.dialogTitle,
      properties: ['openFile', 'multiSelections'],
      filters: [
        { name: text.supportedFiles, extensions: [...ATTACHMENT_EXTENSIONS] },
        { name: text.allFiles, extensions: ['*'] },
      ],
    })
    if (selection.canceled || selection.filePaths.length === 0) return null
    if (context.signal?.aborted) return null
    grantPaths(context, selection.filePaths)
    return collect(selection.filePaths)
  })

  core.register(channels.add, async (params, context) => {
    const paths = Array.isArray(params)
      ? params.filter((filePath): filePath is string => typeof filePath === 'string')
      : []
    const acceptedPaths: string[] = []
    const rejected: string[] = []
    for (const filePath of paths) {
      if (!canRead(context, filePath)) {
        rejected.push(basename(filePath) + ': path not granted to this view')
      } else {
        acceptedPaths.push(filePath)
      }
    }
    const result = await collect(acceptedPaths)
    return { accepted: result.accepted, rejected: [...rejected, ...result.rejected] }
  })

  core.register(channels.pasted, async (params, context) => {
    const values = Array.isArray(params) ? params : [params]
    const ext = typeof values[1] === 'string' ? values[1].toLowerCase() : ''
    const input = values[0]
    const bytes =
      input instanceof ArrayBuffer
        ? new Uint8Array(input)
        : ArrayBuffer.isView(input)
          ? new Uint8Array(input.buffer, input.byteOffset, input.byteLength)
          : null
    const text = messages()
    if (!ATTACHMENT_IMAGE_EXTS.has(ext) || !bytes?.byteLength) {
      return { accepted: [], rejected: [text.notImage] }
    }
    if (bytes.byteLength > MAX_ATTACHMENT_IMAGE_BYTES) {
      return { accepted: [], rejected: [text.imageTooLarge] }
    }
    await mkdir(pastedDirectory, { recursive: true })
    if (!pastedDirectoryPruned) {
      pastedDirectoryPruned = true
      const expiredBefore = Date.now() - 7 * 24 * 60 * 60 * 1000
      try {
        for (const entry of await readdir(pastedDirectory)) {
          const oldPath = join(pastedDirectory, entry)
          try {
            if ((await stat(oldPath)).mtimeMs < expiredBefore) await unlink(oldPath)
          } catch {
            // A concurrent attachment request may have removed the expired file.
          }
        }
      } catch {
        // The directory may disappear between creation and pruning.
      }
    }
    const filePath = join(pastedDirectory, `pasted-${Date.now()}-${randomUUID()}.${ext}`)
    await writeFile(filePath, bytes)
    grantPaths(context, [filePath])
    return collect([filePath])
  })

  core.register(channels.read, async (params, context) => {
    const values = Array.isArray(params) ? params : [params]
    const filePath = values[0]
    const offset = values[1]
    const maxChars = values[2]
    const text = messages()
    if (typeof filePath !== 'string' || !canRead(context, filePath)) {
      return { ok: false, error: 'docs: path not granted to this view' }
    }
    const name = basename(filePath)
    const ext = extname(name).slice(1).toLowerCase()
    if (!ATTACHMENT_EXTENSIONS.has(ext)) {
      return { ok: false, error: text.unsupportedExtension(ext) }
    }
    if (ATTACHMENT_IMAGE_EXTS.has(ext)) return { ok: false, error: text.imageNoText }
    try {
      const info = await stat(filePath)
      if (!info.isFile()) return { ok: false, error: text.notFile }
      if (info.size > MAX_ATTACHMENT_BYTES) return { ok: false, error: text.fileTooLarge }
      const stamp = `${info.mtimeMs}:${info.size}`
      const cached = textCache.get(filePath)
      let extracted = cached?.stamp === stamp ? cached.text : null
      if (extracted === null) {
        const parsed = await parseFileToText(filePath)
        if (!parsed.ok || parsed.kind !== 'text' || parsed.text == null) {
          return { ok: false, error: parsed.error ?? text.parseFailed }
        }
        extracted = parsed.text
        textCache.set(filePath, { stamp, text: extracted })
        if (textCache.size > 8) {
          const oldest = textCache.keys().next().value
          if (oldest) textCache.delete(oldest)
        }
      }
      const start = typeof offset === 'number' && Number.isFinite(offset) ? Math.max(0, Math.floor(offset)) : 0
      const requestedSize =
        typeof maxChars === 'number' && Number.isFinite(maxChars) ? Math.floor(maxChars) : 1
      const size = Math.min(Math.max(1, requestedSize), 48_000)
      return {
        ok: true,
        name,
        totalChars: extracted.length,
        offset: start,
        text: extracted.slice(start, start + size),
      }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register(channels.image, async (params, context) => {
    const filePath = params
    if (typeof filePath !== 'string' || !canRead(context, filePath)) {
      return { ok: false, error: 'docs: path not granted to this view' }
    }
    const name = basename(filePath)
    const ext = extname(name).slice(1).toLowerCase()
    const mime = IMAGE_MIMES[ext]
    if (!mime) return { ok: false, error: `${name}: ${messages().notImage}` }
    try {
      const info = await stat(filePath)
      if (!info.isFile()) return { ok: false, error: `${name}: ${messages().unreadable}` }
      if (info.size > MAX_ATTACHMENT_IMAGE_BYTES) {
        return { ok: false, error: `${name}: ${messages().imageTooLarge}` }
      }
      const bytes = await readFile(filePath)
      return { ok: true, base64: bytes.toString('base64'), mime }
    } catch {
      return { ok: false, error: `${name}: ${messages().unreadable}` }
    }
  })
}
