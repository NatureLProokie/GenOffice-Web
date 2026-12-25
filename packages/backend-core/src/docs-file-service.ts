import { readFile, mkdir, stat } from 'node:fs/promises'
import { basename, join } from 'node:path'
import { pathToFileURL } from 'node:url'
import type { ApiContext } from '@genoffice/api-contract'
import { convertLegacyDocToDocx } from '@genoffice/doc2docx'
import { withTemplateThumbnail } from '@genoffice/docx-engine'
import { imageSizeFromBytes } from '@genoffice/pptx-render'
import { atomicWriteFile } from './atomic-write'
import type { BackendCore } from './core'
import { decryptDocx, isEncryptedDocx } from './docx-encryption'
import { materializeLazyDocx, openLazyDocx, readLazyMedia } from './docx-lazy-media'
import { inlineLazyMediaInHtml, writeMarkdownMedia } from './docx-export-media'
import { rendererStateKey } from './renderer-state-key'

const MAX_OPEN_BYTES = 512 * 1024 * 1024
const TEMPLATE_FILE = /\.(dotx|dotm|dot|docx)$/i

export interface DocsFileHostOptions {
  thumbnail?: (context: ApiContext, preview: unknown, printed: unknown) => Promise<Uint8Array | null>
  canExportPath?: (context: ApiContext, path: string) => boolean
  onExported?: (context: ApiContext, path: string) => void
  confirmLegacyTemplate?: (context: ApiContext, path: string) => Promise<boolean>
  labels?: () => {
    openDocument?: string
    saveAs?: string
    filterWord?: string
    filterImages?: string
    exportHtml?: string
    exportMarkdown?: string
  }
}

interface DocsFileSession {
  organizerPaths: Set<string>
  exportPaths: Set<string>
  protectedTemplatePath: string | null
}

function bytesOf(value: unknown): Buffer | null {
  if (value instanceof ArrayBuffer) return Buffer.from(value)
  if (ArrayBuffer.isView(value)) return Buffer.from(value.buffer, value.byteOffset, value.byteLength)
  return null
}

/** Template, secondary-document and exported-file operations share the caller's lifetime. */
export function registerDocsFileService(
  core: BackendCore,
  options: DocsFileHostOptions & { userDataDir: string },
) {
  const sessions = new Map<string, DocsFileSession>()
  const session = (context: ApiContext): DocsFileSession | null => {
    const key = rendererStateKey(context)
    if (!key || context.signal?.aborted) return null
    let state = sessions.get(key)
    if (!state) {
      state = { organizerPaths: new Set(), exportPaths: new Set(), protectedTemplatePath: null }
      sessions.set(key, state)
      context.signal?.addEventListener('abort', () => sessions.delete(key), { once: true })
    }
    return state
  }
  const handoff = (bytes: Uint8Array, context: ApiContext) => context.handoffBytes?.(bytes) ??
    'data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,' + Buffer.from(bytes).toString('base64')
  const templatesDirectory = async () => {
    const directory = join(options.userDataDir, 'Templates')
    await mkdir(directory, { recursive: true })
    return directory
  }
  const readSecondaryDocument = async (context: ApiContext, organizer: boolean) => {
    const state = session(context)
    if (!state || !context.dialog) return null
    const labels = options.labels?.()
    const selection = await context.dialog.showOpenDialog({
      title: labels?.openDocument ?? 'Open document',
      filters: [{ name: labels?.filterWord ?? 'Word documents', extensions: organizer ? ['docx', 'dotx'] : ['docx'] }],
      properties: ['openFile'],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path || context.signal?.aborted) return null
    if (!(organizer ? /\.do[ct]x$/i : /\.docx$/i).test(path)) return null
    if ((await stat(path)).size > MAX_OPEN_BYTES) throw new Error('document exceeds the 512 MB limit')
    const bytes = await readFile(path)
    if (context.signal?.aborted) return null
    if (isEncryptedDocx(bytes)) return { needsPassword: true as const }
    if (organizer) state.organizerPaths.add(path)
    return { name: basename(path), path, dataUrl: handoff(bytes, context) }
  }
  core.register('docs:pick-docx', (_params, context) => readSecondaryDocument(context, false))
  core.register('docs:organizer-open', (_params, context) => readSecondaryDocument(context, true))
  core.register('docs:organizer-save', async (params, context) => {
    const values = Array.isArray(params) ? params : []
    const path = values[0]
    const bytes = bytesOf(values[1])
    if (typeof path !== 'string' || !session(context)?.organizerPaths.has(path)) {
      return { ok: false, error: 'the file was not opened in the Organizer' }
    }
    if (!bytes || bytes[0] !== 0x50 || bytes[1] !== 0x4b) return { ok: false, error: 'not a document' }
    try {
      await atomicWriteFile(path, bytes)
      return { ok: true }
    } catch (error) {
      return { ok: false, error: String(error) }
    }
  })
  core.register('docs:pick-link-file', async (pictures, context) => {
    if (!context.dialog || context.signal?.aborted) return null
    const selection = await context.dialog.showOpenDialog({
      ...(pictures === true ? { filters: [{ name: options.labels?.().filterImages ?? 'Images',
        extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'] }] } : {}),
      properties: ['openFile'],
    })
    const path = selection.filePaths[0]
    return !selection.canceled && path && !context.signal?.aborted
      ? { url: pathToFileURL(path).href, name: basename(path), path } : null
  })

  core.register('docs:save-template', async (params, context) => {
    const values = Array.isArray(params) ? params : []
    const data = bytesOf(values[1])
    if (!data || !context.dialog || context.signal?.aborted) return { ok: false }
    let thumbnail = await options.thumbnail?.(context, values[2], values[3])
    if (!thumbnail) {
      const printed = bytesOf(values[3])
      const dimensions = printed && imageSizeFromBytes(printed)
      if (printed && printed.length <= 1024 * 1024 && dimensions && dimensions.w <= 640 &&
          printed[0] === 0xff && printed[1] === 0xd8) thumbnail = printed
    }
    const stem = basename(String(values[0] ?? '')).replace(/\.(docx?|dot[xm]?)$/i, '') || 'Template'
    const selection = await context.dialog.showSaveDialog({
      title: options.labels?.().saveAs ?? 'Save template',
      defaultPath: join(await templatesDirectory(), stem + '.dotx'),
      filters: [{ name: options.labels?.().filterWord ?? 'Word documents', extensions: ['dotx'] }],
    })
    if (selection.canceled || !selection.filePath || context.signal?.aborted) return { ok: false }
    const path = /\.dotx$/i.test(selection.filePath) ? selection.filePath : selection.filePath + '.dotx'
    try {
      const { bytes } = await materializeLazyDocx(data)
      const output = thumbnail ? Buffer.from(await withTemplateThumbnail(bytes, thumbnail)) : bytes
      if (context.signal?.aborted) return { ok: false }
      await atomicWriteFile(path, output)
      return { ok: true, path }
    } catch (error) {
      return { ok: false, error: String(error), path }
    }
  })

  const openedTemplate = (path: string, bytes: Uint8Array, context: ApiContext) => ({
    path: '', name: basename(path), dataUrl: handoff(bytes, context), hash: '', template: true as const,
  })
  core.register('docs:open-template', async (fromGallery, context) => {
    const state = session(context)
    if (!state) return null
    state.protectedTemplatePath = null
    let path: string
    if (fromGallery !== undefined) {
      if (typeof fromGallery !== 'string' || fromGallery !== basename(fromGallery) || !TEMPLATE_FILE.test(fromGallery)) return null
      path = join(await templatesDirectory(), fromGallery)
    } else {
      if (!context.dialog) return null
      const selection = await context.dialog.showOpenDialog({
        title: options.labels?.().openDocument ?? 'Open template', defaultPath: await templatesDirectory(),
        filters: [{ name: options.labels?.().filterWord ?? 'Word documents', extensions: ['dotx', 'dotm', 'dot', 'docx'] }],
        properties: ['openFile'],
      })
      if (selection.canceled || !selection.filePaths[0]) return null
      path = selection.filePaths[0]
    }
    if (context.signal?.aborted) return null
    const info = await stat(path).catch(() => null)
    if (!info?.isFile()) return null
    if (/\.dot$/i.test(path)) {
      if (info.size > MAX_OPEN_BYTES) throw new Error('document exceeds the 512 MB limit')
      const confirmed = options.confirmLegacyTemplate
        ? await options.confirmLegacyTemplate(context, path)
        : (await context.dialog?.showMessageBox({
            type: 'warning', message: 'Convert this Word 97-2003 template?',
            detail: 'Some formatting may change during conversion.', buttons: ['Continue', 'Cancel'], cancelId: 1,
          }))?.response === 0
      if (!confirmed || context.signal?.aborted) return null
      const converted = await convertLegacyDocToDocx(new Uint8Array(await readFile(path)))
      return context.signal?.aborted ? null : openedTemplate(path, converted.docx, context)
    }
    const lazy = await openLazyDocx(path, rendererStateKey(context)!)
    if ((lazy?.bytes.length ?? info.size) > MAX_OPEN_BYTES) throw new Error('document exceeds the 512 MB limit')
    const bytes = lazy?.bytes ?? await readFile(path)
    if (context.signal?.aborted) return null
    if (isEncryptedDocx(bytes)) {
      state.protectedTemplatePath = path
      return { needsPassword: true, path, name: basename(path), template: true }
    }
    return openedTemplate(path, bytes, context)
  })
  core.register('docs:open-template-decrypt', async (password, context) => {
    const path = session(context)?.protectedTemplatePath
    if (!path || typeof password !== 'string' || !password) return { ok: false, reason: 'error', error: 'invalid arguments' }
    try {
      const plain = await decryptDocx(await readFile(path), password)
      if (plain.length > MAX_OPEN_BYTES) return { ok: false, reason: 'error', error: 'too large' }
      if (context.signal?.aborted) return { ok: false, reason: 'error', error: 'renderer closed' }
      return { ok: true, result: openedTemplate(path, plain, context) }
    } catch (error) {
      const reason = error && typeof error === 'object' && 'reason' in error ? String(error.reason) : 'error'
      return { ok: false, reason, error: error instanceof Error ? error.message : String(error) }
    }
  })

  const exportText = async (params: unknown, context: ApiContext, markdown: boolean) => {
    const values = Array.isArray(params) ? params : []
    const text = values[1]
    const images = values[2]
    const state = session(context)
    if (!state || typeof text !== 'string' || !text) return { ok: false, error: 'empty document' }
    if (markdown && !Array.isArray(images)) return { ok: false, error: 'bad image list' }
    let path = values[markdown ? 3 : 2]
    const job = context.headlessExport
    const jobTarget = !markdown && job?.editor === 'docs' && job.format === 'html' && path === job.outputPath
    if (path && (typeof path !== 'string' || (!jobTarget && !state.exportPaths.has(path) && !options.canExportPath?.(context, path)))) {
      return { ok: false, error: 'export target is not an authorized path' }
    }
    if (!path) {
      if (!context.dialog) return { ok: false }
      const extension = markdown ? 'md' : 'html'
      const labels = options.labels?.()
      const selection = await context.dialog.showSaveDialog({
        title: (markdown ? labels?.exportMarkdown : labels?.exportHtml) ?? 'Export document',
        defaultPath: String(values[0] ?? 'Untitled').replace(/\.docx$/i, '') + '.' + extension,
        filters: [{ name: markdown ? 'Markdown' : 'HTML', extensions: [extension] }],
      })
      if (selection.canceled || !selection.filePath || context.signal?.aborted) return { ok: false }
      path = selection.filePath
      state.exportPaths.add(path)
    }
    if (context.signal?.aborted) return { ok: false }
    try {
      let output = text
      let written = 0
      if (markdown) {
        written = await writeMarkdownMedia(path, images)
        const mediaDir = encodeURIComponent(basename(path).replace(/\.md$/i, '') + '_files')
          .replace(/[()]/g, (character) => character === '(' ? '%28' : '%29')
        output = text.split('__genoffice_media__/').join(mediaDir + '/')
      } else {
        output = await inlineLazyMediaInHtml(text, readLazyMedia)
      }
      if (context.signal?.aborted) return { ok: false }
      await atomicWriteFile(path, Buffer.from(output, 'utf8'))
      if (!job) {
        try { options.onExported?.(context, path) } catch {}
      }
      return { ok: true, path, ...(markdown ? { imagesDropped: images.length - written } : {}) }
    } catch (error) {
      return { ok: false, error: String(error), path }
    }
  }
  core.register('docs:export-html', (params, context) => exportText(params, context, false))
  core.register('docs:export-markdown', (params, context) => exportText(params, context, true))
  return {
    authorizeExportPath(context: ApiContext, path: string) {
      session(context)?.exportPaths.add(path)
    },
    closeRenderer(context: ApiContext) {
      const key = rendererStateKey(context)
      if (key) sessions.delete(key)
    },
  }
}
