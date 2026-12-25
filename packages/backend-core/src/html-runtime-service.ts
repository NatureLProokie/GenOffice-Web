import { existsSync } from 'node:fs'
import { randomInt } from 'node:crypto'
import { mkdir, open, readFile, stat } from 'node:fs/promises'
import { dirname, extname, join, relative, resolve } from 'node:path'
import { tmpdir } from 'node:os'
import { ApiError, type ApiContext } from '@genoffice/api-contract'
import {
  HTML_CHANNELS,
  type ExportDocxRequest,
  type ExportHtmlRequest,
  type ExportPdfRequest,
  type ExportResult,
  type ImageData,
  type PrintResult,
  type SaveHtmlRequest,
  type SaveHtmlResult,
} from '@genoffice/api-contract/html'
import { documentMediaRoots, generateImageTool } from '@genoffice/ai-search'
import { fetchRemoteImage, MAX_REMOTE_IMAGE_BYTES, readBodyCapped } from '@genoffice/electron-utils/remote-image'
import { createDocumentDiskWatcher, type DocumentDiskWatcher } from '@genoffice/electron-utils/disk-watch'
import type { HeadlessExportTarget } from '@genoffice/electron-utils/headless-export'
import { atomicWriteFile } from './atomic-write'
import type { BackendCore } from './core'
import type { LibraryStore } from './library'
import { rendererStateKey } from './renderer-state-key'
import { registerDocsAttachmentsService, type DocsAttachmentMessages } from './docs-attachments-service'
import {
  copyImageIntoOwnedAssets,
  discardPendingOwnedAssets,
  extractHtmlAssetReferences,
  isInDocDir,
  pendingOwnedAssetsForDocument,
  prepareAssetsForSaveAs,
  reconcileOwnedAssets,
  renameOwnedAssetDocument,
  resolveSafeRelativeImagePath,
  resolveSourcePendingAfterSaveAs,
  rollbackPreparedSaveAsAssets,
  writeImageIntoOwnedAssets,
} from './html/asset-lifecycle'
import { ASSET_SNIFF_BYTES, PREVIEW_ASSET_EXTS, editableImageMime, extensionlessAssetMime } from './html/asset-mime'
import { assetBaseHref, buildPreviewDocument, previewUrlFor } from './html/preview-document'
import { renderHtmlToDocx, type HtmlDocxHost } from './html-docx-conversion'
import { inlineImagesForSingleFile, singleFileExportBaseName } from './html/single-file-html'

export { buildPreviewDocument, previewUrlFor, assetBaseHref } from './html/preview-document'

export interface HtmlRuntimeOptions {
  userDataDir: string
  tempDir?: string
  library: LibraryStore
  defaultSaveDir(): string
  currentPath?(context: ApiContext): string | null | undefined
  openedPaths?(): Iterable<string>
  canReadPath?(context: ApiContext, path: string): boolean
  canReadAttachment?(context: ApiContext, path: string): boolean
  diskWatcher?(context: ApiContext): DocumentDiskWatcher | undefined
  previewOwner?(context: ApiContext): number | undefined
  consumeHeadlessExport?(context: ApiContext): HeadlessExportTarget | null
  headless?(): boolean
  labels?(): { saveTitle: string; fileFilter: string; untitledFile: string; pickImage: string; imageFilter: string }
  attachmentMessages?(): DocsAttachmentMessages
  onSaved?(context: ApiContext, path: string, previousPath: string | null): void | Promise<void>
  onSaveResult?(context: ApiContext, result: SaveHtmlResult): void
  onExported?(context: ApiContext, path: string, kind: 'docx' | 'pdf' | 'html'): void
  prepareDocxExport?(context: ApiContext, path: string): Promise<boolean>
  htmlDocx?: HtmlDocxHost
  printPdf?(html: string, documentPath: string | null): Promise<Uint8Array>
  printDocument?(html: string, documentPath: string | null): Promise<PrintResult>
}

interface HtmlSession {
  context: ApiContext
  path: string | null
  previewId: number
  previewText?: string
  watcher: DocumentDiskWatcher
  ownsWatcher: boolean
  ready: Promise<void>
  pending: Promise<unknown>
  closed: boolean
}

const IMAGE_MIMES: Record<string, ImageData['mime']> = {
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
}
const ASSET_MIMES: Record<string, string> = {
  ...IMAGE_MIMES,
  '.webp': 'image/webp', '.svg': 'image/svg+xml', '.bmp': 'image/bmp', '.avif': 'image/avif', '.ico': 'image/x-icon',
  '.css': 'text/css; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.mjs': 'text/javascript; charset=utf-8',
  '.woff': 'font/woff', '.woff2': 'font/woff2', '.ttf': 'font/ttf', '.otf': 'font/otf',
  '.mp4': 'video/mp4', '.webm': 'video/webm', '.mp3': 'audio/mpeg', '.ogg': 'audio/ogg', '.wav': 'audio/wav',
}

function nameStem(value: unknown): string {
  return typeof value === 'string' ? value.replace(/[/\\:*?"<>|]/g, '_').slice(0, 80).trim() : ''
}

export function registerHtmlRuntimeService(core: BackendCore, options: HtmlRuntimeOptions) {
  const sessions = new Map<string, HtmlSession>()
  const previews = new Map<number, HtmlSession>()
  const newPreviewId = (): number => randomInt(1, 2 ** 48)
  const labels = () => options.labels?.() ?? {
    saveTitle: 'Save HTML Document', fileFilter: 'HTML Documents', untitledFile: 'Untitled',
    pickImage: 'Choose an Image', imageFilter: 'Images',
  }

  function session(context: ApiContext): HtmlSession {
    const key = rendererStateKey(context)
    if (!key) throw new ApiError('invalid-argument', 'HTML requires a renderer or session identity')
    let state = sessions.get(key)
    const currentPath = options.currentPath?.(context)
    if (!state) {
      let path = currentPath ?? null
      if (context.transport !== 'electron' && !path && typeof context.meta?.url === 'string') {
        path = new URL(context.meta.url, 'http://localhost').searchParams.get('path') || null
      }
      const suppliedWatcher = options.diskWatcher?.(context)
      const watcher = suppliedWatcher ?? createDocumentDiskWatcher((changedPath) => {
        context.emit?.(HTML_CHANNELS.fileChangedOnDisk, changedPath)
      })
      state = {
        context,
        path, previewId: newPreviewId(), watcher, ownsWatcher: !suppliedWatcher,
        ready: !suppliedWatcher && path ? watcher.watch(path) : Promise.resolve(),
        pending: Promise.resolve(), closed: false,
      }
      sessions.set(key, state)
      previews.set(state.previewId, state)
      const created = state
      context.signal?.addEventListener('abort', () => {
        created.closed = true
        sessions.delete(key)
        previews.delete(created.previewId)
        void created.pending.finally(() => {
          if (created.ownsWatcher) created.watcher.dispose()
        })
      }, { once: true })
    } else if (currentPath !== undefined && state.path !== currentPath) {
      state.path = currentPath
      if (state.ownsWatcher) state.ready = state.watcher.watch(currentPath)
    }
    return state
  }

  core.paths.observe(function* (){
    for(const state of sessions.values()){
      const path=state.path
      if(!path||state.closed||state.context.transport==='electron')continue
      yield {path,move:async (target:string)=>{
        state.path=target
        state.ready=state.watcher.watch(target)
        state.context.emit?.(HTML_CHANNELS.fileRenamed,target)
        await Promise.all([state.ready,renameOwnedAssetDocument(path,target)])
      }}
    }
  })

  function serial<T>(state: HtmlSession, operation: () => Promise<T>): Promise<T> {
    const result = state.pending.then(async () => {
      await state.ready
      if (state.closed) throw new Error('HTML document is closed')
      return operation()
    })
    state.pending = result.catch(() => {})
    return result
  }

  function previewEntryFor(id: number) {
    const state = previews.get(id)
    if (state?.previewText === undefined || state.closed) return null
    const baseHref = state.path ? assetBaseHref(dirname(state.path)) : null
    return { text: state.previewText, baseHref, bytes: Buffer.from(buildPreviewDocument(state.previewText, baseHref)) }
  }

  async function save(context: ApiContext, request: SaveHtmlRequest): Promise<SaveHtmlResult> {
    if (typeof request?.text !== 'string') return { ok: false, error: 'html: bad save request' }
    if (request.imageSources !== undefined && (!Array.isArray(request.imageSources) || request.imageSources.some((src) => typeof src !== 'string'))) {
      return { ok: false, error: 'html: bad image references' }
    }
    const state = session(context)
    return serial(state, async () => {
      const previousPath = state.path
      let target = previousPath
      const saveAs = request.mode === 'saveAs'
      if (saveAs || !target) {
        const directory = core.paths.newFileFolder(context) ?? options.defaultSaveDir()
        const suggested = nameStem(request.suggestedName)
        const text = labels()
        if (!saveAs && !target && suggested) {
          await mkdir(directory, { recursive: true })
          target = join(directory, suggested + '.html')
          let index = 1
          while (existsSync(target) || [...sessions.values()].some((other) => other.path === target)) {
            target = join(directory, suggested + '-' + index++ + '.html')
          }
        } else {
          const defaultPath = previousPath ?? join(directory, (nameStem(request.defaultName) || text.untitledFile) + '.html')
          const picked = await context.dialog?.showSaveDialog({ title: text.saveTitle, defaultPath, filters: [{ name: text.fileFilter, extensions: ['html', 'htm'] }] })
          if (!picked || picked.canceled) return { ok: true, canceled: true }
          target = picked.filePath ?? null
        }
      }
      if (!target || state.closed) return { ok: false, error: 'html: no save target' }
      const pending = previousPath ? await pendingOwnedAssetsForDocument(previousPath) : []
      const references = [...new Set([...(request.imageSources ?? []), ...extractHtmlAssetReferences(request.text)])]
      const prepared = previousPath && resolve(dirname(previousPath)) !== resolve(dirname(target))
        ? await prepareAssetsForSaveAs(previousPath, target, request.text, references)
        : null
      if (previousPath === target && request.overwrite !== true && !(await state.watcher.isCurrent())) {
        if (prepared) await rollbackPreparedSaveAsAssets(prepared)
        return { ok: false, error: 'html: file changed on disk', conflict: true }
      }
      state.watcher.beginOwnWrite()
      try {
        await atomicWriteFile(target, Buffer.from(prepared?.text ?? request.text))
      } catch (error) {
        if (prepared) await rollbackPreparedSaveAsAssets(prepared).catch(() => {})
        throw error
      } finally {
        await state.watcher.endOwnWrite(target)
      }
      state.path = target
      options.library.recordRecentFile(target)
      const reconciled = await reconcileOwnedAssets(target, prepared?.imageSources ?? references, {
        pendingNames: prepared ? prepared.created.map((item) => item.name) : previousPath === target ? pending : [],
      })
      if (reconciled.errors.length) console.warn('[html] asset reconciliation incomplete:', reconciled.errors)
      if (saveAs && previousPath && resolve(previousPath) !== resolve(target)) {
        const result = await resolveSourcePendingAfterSaveAs(previousPath, pending)
        if (result.errors.length) console.warn('[html] source asset reconciliation incomplete:', result.errors)
      }
      await options.onSaved?.(context, target, previousPath)
      return { ok: true, path: target, ...(prepared?.rewrites.length ? { imageRewrites: prepared.rewrites } : {}) }
    })
  }

  async function readHead(path: string): Promise<Uint8Array> {
    const handle = await open(path, 'r')
    try {
      const bytes = Buffer.alloc(ASSET_SNIFF_BYTES)
      const result = await handle.read(bytes, 0, bytes.length, 0)
      return bytes.subarray(0, result.bytesRead)
    } finally {
      await handle.close()
    }
  }

  async function readAsset(path: string, accept: string) {
    const target = resolve(path)
    try {
      if (!(await stat(target)).isFile()) return { status: 404 }
    } catch { return { status: 404 } }
    const paths = new Set([...sessions.values()].map((state) => state.path).filter((entry): entry is string => !!entry))
    for (const path of options.openedPaths?.() ?? []) paths.add(path)
    let allowed = false
    for (const path of paths) {
      const dir = resolve(dirname(path))
      if (isInDocDir(target, dir) && await resolveSafeRelativeImagePath(path, relative(dir, target))) {
        allowed = true
        break
      }
    }
    if (!allowed) return { status: 403 }
    const ext = extname(target).toLowerCase()
    const mime = PREVIEW_ASSET_EXTS.has(ext) ? ASSET_MIMES[ext] : extensionlessAssetMime(target, await readHead(target), accept)
    return mime ? { status: 200, mime, bytes: await readFile(target) } : { status: 404 }
  }

  core.register(HTML_CHANNELS.consumePending, (_params, context) => session(context).path)
  core.register(HTML_CHANNELS.consumeHeadlessExport, (_params, context) => {
    const job = context.headlessExport
    if (!job) return options.consumeHeadlessExport?.(context) ?? null
    if (job.editor !== 'html' || job.format === 'html') return null
    const outPath = job.takeOutputPath()
    return outPath ? { outPath, format: job.format } : null
  })
  core.register(HTML_CHANNELS.readFile, async (path, context) => {
    const state = session(context)
    if (typeof path !== 'string' || state.path !== path || options.canReadPath?.(context, path) === false) {
      throw new ApiError('permission-denied', 'html: path not granted to this view')
    }
    await state.ready
    return readFile(path, 'utf8')
  })
  core.register(HTML_CHANNELS.save, async (request, context) => {
    let result: SaveHtmlResult
    try { result = await save(context, request as SaveHtmlRequest) }
    catch (error) { result = { ok: false, error: error instanceof Error ? error.message : String(error) } }
    options.onSaveResult?.(context, result)
    return result
  })
  core.register(HTML_CHANNELS.previewUpdate, (text, context) => {
    if (typeof text === 'string') session(context).previewText = text
  })
  core.register(HTML_CHANNELS.previewInfo, (_params, context) => {
    const owner = options.previewOwner?.(context)
    const state = session(owner === undefined ? context : { ...context, senderId: owner })
    return { url: previewUrlFor(state.previewId) }
  })
  core.register(HTML_CHANNELS.presentFullScreen, async (on, context) => {
    if (typeof on !== 'boolean') throw new ApiError('invalid-argument', 'Invalid fullscreen state.')
    await context.presentFullScreen?.(on)
  })
  core.register(HTML_CHANNELS.presentNewTab, async (title, context) => {
    const label = typeof title === 'string' ? title : ''
    return context.presentNewTab ? await context.presentNewTab(label) : false
  })
  core.register('html:read-preview', (id) => typeof id === 'number' ? previewEntryFor(id) : null)
  core.register(HTML_CHANNELS.ackFileChangedOnDisk, async (_params, context) => {
    const state = session(context)
    await state.ready
    await state.watcher.acknowledge()
  })
  core.register('html:discard-pending-assets', (_params, context) => {
    const path = session(context).path
    return path ? discardPendingOwnedAssets(path) : { deleted: [], preserved: [], errors: [] }
  })
  core.register('html:read-asset', async (params) => {
    const input = params as { path?: unknown; accept?: unknown }
    return typeof input?.path === 'string' ? readAsset(input.path, String(input.accept ?? '*/*')) : { status: 400 }
  })
  core.register(HTML_CHANNELS.pickImage, async (_params, context) => {
    const state = session(context)
    return serial(state, async () => {
      if (!state.path) return null
      const text = labels()
      const picked = await context.dialog?.showOpenDialog({ title: text.pickImage, filters: [{ name: text.imageFilter, extensions: ['png', 'jpg', 'jpeg', 'gif'] }], properties: ['openFile'] })
      return picked && !picked.canceled && picked.filePaths[0] && !state.closed
        ? copyImageIntoOwnedAssets(state.path, picked.filePaths[0]) : null
    })
  })
  core.register(HTML_CHANNELS.saveImage, async (params, context) => {
    const state = session(context)
    const data = params as { base64?: unknown; ext?: unknown }
    const ext = String(data?.ext ?? '').toLowerCase()
    if (typeof data?.base64 !== 'string' || !data.base64 || !IMAGE_MIMES['.' + ext]) return null
    return serial(state, async () => state.path
      ? writeImageIntoOwnedAssets(state.path, 'image.' + ext, Buffer.from(data.base64 as string, 'base64')) : null)
  })
  core.register(HTML_CHANNELS.readImage, async (src, context): Promise<ImageData | null> => {
    const path = session(context).path
    if (!path || typeof src !== 'string' || /^[a-z][a-z0-9+.-]*:/i.test(src)) return null
    const target = await resolveSafeRelativeImagePath(path, src)
    if (!target) return null
    try {
      const mime = IMAGE_MIMES[extname(target).toLowerCase()] ?? editableImageMime(await readHead(target))
      return mime ? { base64: (await readFile(target)).toString('base64'), mime } : null
    } catch { return null }
  })
  core.register(HTML_CHANNELS.fetchImage, async (url): Promise<ImageData | null> => {
    if (typeof url !== 'string') return null
    try {
      const response = await fetchRemoteImage(url)
      if (!response?.ok) return null
      const mime = response.headers.get('content-type')?.split(';')[0].toLowerCase()
      if (!mime || !Object.values(IMAGE_MIMES).includes(mime as ImageData['mime'])) return null
      return { base64: Buffer.from(await readBodyCapped(response, MAX_REMOTE_IMAGE_BYTES)).toString('base64'), mime: mime as ImageData['mime'] }
    } catch { return null }
  })
  core.register(HTML_CHANNELS.aiGenerateImage, (params, context) => {
    const data = params as { prompt?: unknown; aspectRatio?: unknown }
    return generateImageTool(join(options.userDataDir, 'ai-settings.json'), {
      prompt: String(data?.prompt ?? ''), aspectRatio: data?.aspectRatio ? String(data.aspectRatio) : undefined,
    }, { mediaRoots: documentMediaRoots(session(context).path, join(options.tempDir ?? tmpdir(), 'genoffice-pasted')) })
  })

  async function exportDocument(request: ExportDocxRequest | ExportPdfRequest | ExportHtmlRequest, context: ApiContext, kind: 'docx' | 'pdf' | 'html'): Promise<ExportResult> {
    if (typeof request?.html !== 'string') return { ok: false, error: 'html: bad export request' }
    const stem = nameStem(request.suggestedName) || labels().untitledFile
    const name = kind === 'html' ? singleFileExportBaseName(stem) : stem
    const job = context.headlessExport
    if (job && (job.editor !== 'html' || job.format !== kind || job.outputPath !== request.outPath)) {
      return { ok: false, error: 'Invalid HTML export target' }
    }
    const picked = (job || options.headless?.()) && request.outPath
      ? { canceled: false, filePath: request.outPath }
      : await context.dialog?.showSaveDialog({ defaultPath: join(options.defaultSaveDir(), name + '.' + kind), filters: [{ name: kind.toUpperCase(), extensions: [kind] }] })
    if (!picked || picked.canceled || !picked.filePath) return { ok: true, canceled: true }
    const path = session(context).path
    try {
      if (kind === 'html') {
        if (path && resolve(path) === resolve(picked.filePath)) return { ok: false, error: 'single-file export cannot overwrite the open document' }
        const result = await inlineImagesForSingleFile(request.html, path)
        await atomicWriteFile(picked.filePath, Buffer.from(result.html))
        options.onExported?.(context, picked.filePath, kind)
        return { ok: true, path: picked.filePath, ...(result.skipped.length ? { skipped: result.skipped } : {}) }
      }
      if (kind === 'docx' && options.prepareDocxExport && !(await options.prepareDocxExport(context, picked.filePath))) return { ok: true, canceled: true }
      const bytes = kind === 'docx'
        ? await (options.htmlDocx && renderHtmlToDocx(options.htmlDocx, {
          html: request.html, documentPath: path, signal: context.signal,
        }))
        : await options.printPdf?.(request.html, path)
      if (!bytes) throw new Error('HTML ' + kind.toUpperCase() + ' export is unavailable')
      context.signal?.throwIfAborted()
      await atomicWriteFile(picked.filePath, bytes)
      if (!job) options.onExported?.(context, picked.filePath, kind)
      return { ok: true, path: picked.filePath }
    } catch (error) { return { ok: false, error: error instanceof Error ? error.message : String(error) } }
  }
  core.register(HTML_CHANNELS.exportHtml, (request, context) => exportDocument(request as ExportHtmlRequest, context, 'html'))
  core.register(HTML_CHANNELS.exportPdf, (request, context) => exportDocument(request as ExportPdfRequest, context, 'pdf'))
  core.register(HTML_CHANNELS.exportDocx, (request, context) => exportDocument(request as ExportDocxRequest, context, 'docx'))
  core.register(HTML_CHANNELS.printHtml, async (request, context): Promise<PrintResult> => {
    const data = request as { html?: unknown }
    if (typeof data?.html !== 'string') return { ok: false, error: 'html: bad print request' }
    return await (options.printDocument?.(data.html, session(context).path) ?? { ok: false as const, error: 'Printing is unavailable' })
  })
  registerDocsAttachmentsService(core, {
    channelPrefix: 'html:', tempDir: options.tempDir,
    canReadPath: options.canReadAttachment, messages: options.attachmentMessages,
  })
  return {
    previewEntryFor,
    async close() {
      const states = [...sessions.values()]
      for (const state of states) state.closed = true
      await Promise.all(states.map(async (state) => {
        await state.pending
        if (state.ownsWatcher) state.watcher.dispose()
      }))
      sessions.clear()
      previews.clear()
    },
  }
}
