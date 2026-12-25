import { existsSync } from 'node:fs'
import { mkdir, readFile } from 'node:fs/promises'
import { dirname, extname, join, relative, resolve } from 'node:path'
import { ApiError, type ApiContext } from '@genoffice/api-contract'
import {
  MARKDOWN_CHANNELS,
  MAX_PASTED_IMAGE_BYTES,
  type ExportDocxRequest,
  type ExportPdfRequest,
  type ExportResult,
  type ImageData,
  type ImageExportPreparation,
  type SaveMarkdownRequest,
  type SaveMarkdownResult,
  type WikiCreateNoteResult,
} from '@genoffice/api-contract/markdown'
import { normalizeMarkdownTheme } from '@genoffice/api-contract/markdown-theme'
import { normalizeMarkdownPageSize, sheetFromRequest } from '@genoffice/api-contract/markdown-page'
import {
  EXPORT_IMAGE_EXTS,
  EXPORT_IMAGE_MIME_BY_EXT,
  remoteExportImageMime,
} from '@genoffice/api-contract/markdown-export-image-mime'
import { documentMediaRoots, generateImageTool } from '@genoffice/ai-search'
import { decodeDataUrl, suggestImageFileName } from '@genoffice/electron-utils/image-data'
import {
  fetchRemoteImage,
  MAX_REMOTE_IMAGE_BYTES,
  readBodyCapped,
} from '@genoffice/electron-utils/remote-image'
import {
  createDocumentDiskWatcher,
  type DocumentDiskWatcher,
} from '@genoffice/electron-utils/disk-watch'
import type { BackendCore } from './core'
import type { LibraryStore } from './library'
import { atomicWriteFile } from './atomic-write'
import { rendererStateKey } from './renderer-state-key'
import { readAppSettings, writeAppSetting } from './settings'
import {
  copyImageIntoOwnedAssets,
  discardPendingOwnedAssets,
  extractMarkdownImageSources,
  isInDocDir,
  pendingOwnedAssetsForDocument,
  prepareAssetsForSaveAs,
  reconcileOwnedAssets,
  renameOwnedAssetDocument,
  resolveSafeRelativeImagePath,
  resolveSafeVaultImagePath,
  resolveSourcePendingAfterSaveAs,
  rollbackPreparedSaveAsAssets,
  writeImageIntoOwnedAssets,
} from './markdown/asset-lifecycle'
import {
  createMarkdownConversionSession,
  writeMarkdownConversion,
} from './markdown/conversion-lifecycle'
import {
  normalizeImageHostConfig,
  isImageHostUsable,
  uploadImageToHost,
} from './markdown/image-host'
import { ImageExportSessions } from './markdown/image-export'
import { nodeFs, resolveWikiLinks } from './markdown/wiki-resolve'
import { listWikiNotes } from './markdown/wiki-notes'
import { createWikiNote } from './markdown/wiki-create'
import { wikiHeads } from './markdown/wiki-heads'
import {
  nodeVaultFs,
  warmWikiIndex,
  wikiBacklinks,
  wikiGraph,
  wikiTags,
} from './markdown/wiki-index'
import { rememberWikiFragment, takeWikiFragment } from './markdown/wiki-fragment'

export interface MarkdownRuntimeOptions {
  userDataDir: string
  defaultSaveDir(): string
  library: LibraryStore
  openedPaths?(): Iterable<string>
  currentPath?(context: ApiContext): string | null | undefined
  canReadPath?(context: ApiContext, path: string): boolean
  diskWatcher?(context: ApiContext): DocumentDiskWatcher | undefined
  consumeHeadlessExport?(context: ApiContext): string | null
  headless?: () => boolean
  labels?: () => {
    saveTitle: string
    fileFilter: string
    untitledFile: string
    pickImage: string
    imageFilter: string
    saveImage: string
  }
  onSaved?(context: ApiContext, path: string, previousPath: string | null): void | Promise<void>
  onSaveResult?(context: ApiContext, result: SaveMarkdownResult): void
  onExported?(context: ApiContext, path: string, kind: 'docs' | 'pdf' | 'images'): void
  printHtmlPdf?(html: string, pageSize?: { width: number; height: number }): Promise<Buffer>
}

interface MarkdownSession {
  context: ApiContext
  owner: number
  path: string | null
  watcher: DocumentDiskWatcher
  ownsWatcher: boolean
  ready: Promise<void>
  pending: Promise<unknown>
  closed: boolean
}

function fileNameStem(raw: string | undefined): string {
  return (raw ?? '')
    .replace(/[/\\:*?"<>|]/g, '_')
    .slice(0, 80)
    .trim()
}

/** Markdown documents, vault queries, images, and export persistence for every adapter. */
export function registerMarkdownRuntimeService(core: BackendCore, options: MarkdownRuntimeOptions) {
  const sessions = new Map<string, MarkdownSession>()
  const imageExports = new ImageExportSessions()
  const vaultFs = nodeFs()
  const settingsPath = join(options.userDataDir, 'markdown-settings.json')
  let nextOwner = 1
  let conversionSession: Promise<string> | undefined

  const labels = () =>
    options.labels?.() ?? {
      saveTitle: 'Save Markdown Document',
      fileFilter: 'Text Files (Markdown, TXT, JSON)',
      untitledFile: 'Untitled',
      pickImage: 'Choose an Image',
      imageFilter: 'Images',
      saveImage: 'Save Image',
    }

  function session(context: ApiContext): MarkdownSession {
    const key = rendererStateKey(context)
    if (!key)
      throw new ApiError('invalid-argument', 'Markdown requires a renderer or session identity')
    let state = sessions.get(key)
    const hostPath = options.currentPath?.(context)
    if (!state) {
      let path = hostPath ?? null
      if (context.transport !== 'electron' && !path && typeof context.meta?.url === 'string') {
        path = new URL(context.meta.url, 'http://localhost').searchParams.get('path') || null
      }
      const suppliedWatcher = options.diskWatcher?.(context)
      const watcher =
        suppliedWatcher ??
        createDocumentDiskWatcher((changedPath) => {
          context.emit?.(MARKDOWN_CHANNELS.fileChangedOnDisk, changedPath)
        })
      state = {
        context,
        owner: nextOwner++,
        path,
        watcher,
        ownsWatcher: !suppliedWatcher,
        ready: !suppliedWatcher && path ? watcher.watch(path) : Promise.resolve(),
        pending: Promise.resolve(),
        closed: false,
      }
      sessions.set(key, state)
      const created = state
      context.signal?.addEventListener(
        'abort',
        () => {
          created.closed = true
          sessions.delete(key)
          void created.pending
            .finally(async () => {
              if (created.ownsWatcher) created.watcher.dispose()
              await imageExports.dispose(created.owner)
            })
            .catch((error) => console.warn('[markdown] session cleanup:', error))
        },
        { once: true },
      )
    } else if (hostPath !== undefined && hostPath !== state.path) {
      state.path = hostPath
      if (state.ownsWatcher) state.ready = state.watcher.watch(hostPath)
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
        state.context.emit?.(MARKDOWN_CHANNELS.fileRenamed,target)
        await Promise.all([state.ready,renameOwnedAssetDocument(path,target)])
      }}
    }
  })

  function serial<T>(state: MarkdownSession, operation: () => Promise<T>): Promise<T> {
    const result = state.pending.then(async () => {
      await state.ready
      if (state.closed) throw new Error('Markdown document is closed')
      return operation()
    })
    state.pending = result.catch(() => {})
    return result
  }

  async function downloadRemoteImage(url: string): Promise<ImageData | null> {
    try {
      const response = await fetchRemoteImage(url)
      if (!response?.ok) return null
      const bytes = await readBodyCapped(response, MAX_REMOTE_IMAGE_BYTES)
      const mime = remoteExportImageMime(bytes, response.headers.get('content-type'), url)
      return mime ? { base64: Buffer.from(bytes).toString('base64'), mime } : null
    } catch {
      return null
    }
  }

  async function readImage(context: ApiContext, src: unknown): Promise<ImageData | null> {
    if (typeof src !== 'string') return null
    if (/^https?:/i.test(src)) return downloadRemoteImage(src)
    const path = session(context).path
    if (!path || /^[a-z][a-z0-9+.-]*:/i.test(src)) return null
    const target = await resolveSafeRelativeImagePath(path, src)
    const mime = target && EXPORT_IMAGE_MIME_BY_EXT[extname(target).toLowerCase()]
    if (!target || !mime) return null
    try {
      return { base64: (await readFile(target)).toString('base64'), mime }
    } catch {
      return null
    }
  }

  async function saveTarget(
    context: ApiContext,
    request: SaveMarkdownRequest,
    current: string | null,
  ) {
    if (request.mode !== 'saveAs' && current) return current
    const proposed = fileNameStem(request.defaultName)
    const dir = core.paths.newFileFolder(context) ?? options.defaultSaveDir()
    if (request.mode !== 'saveAs' && !current && request.suggestedName) {
      const base = fileNameStem(request.suggestedName)
      if (base) {
        await mkdir(dir, { recursive: true })
        let target = join(dir, base + '.md')
        for (let index = 1; existsSync(target); index++)
          target = join(dir, base + '-' + index + '.md')
        return target
      }
    }
    const text = labels()
    const defaultPath = proposed
      ? join(current ? dirname(current) : dir, proposed + (current ? extname(current) : '.md'))
      : (current ?? join(dir, text.untitledFile + '.md'))
    const picked = await context.dialog?.showSaveDialog({
      title: text.saveTitle,
      defaultPath,
      filters: [{ name: text.fileFilter, extensions: ['md', 'markdown', 'txt', 'json'] }],
    })
    return picked && !picked.canceled ? (picked.filePath ?? null) : null
  }

  async function save(
    context: ApiContext,
    request: SaveMarkdownRequest,
  ): Promise<SaveMarkdownResult> {
    if (typeof request?.text !== 'string') return { ok: false, error: 'markdown: bad save request' }
    if (
      request.imageSources !== undefined &&
      (!Array.isArray(request.imageSources) ||
        request.imageSources.some((source) => typeof source !== 'string'))
    ) {
      return { ok: false, error: 'markdown: bad image references' }
    }
    const state = session(context)
    return serial<SaveMarkdownResult>(state, async () => {
      const current = state.path
      const pending = current ? await pendingOwnedAssetsForDocument(current) : []
      const target = await saveTarget(context, request, current)
      if (!target) return { ok: true, canceled: true }
      if (state.closed) throw new Error('Markdown document is closed')
      const isNewPath = current !== target
      const sources = [
        ...new Set([...(request.imageSources ?? []), ...extractMarkdownImageSources(request.text)]),
      ]
      const prepared =
        current && resolve(dirname(current)) !== resolve(dirname(target))
          ? await prepareAssetsForSaveAs(current, target, request.text, sources)
          : null
      if (!isNewPath && request.overwrite !== true && !(await state.watcher.isCurrent())) {
        if (prepared) await rollbackPreparedSaveAsAssets(prepared).catch(() => {})
        return { ok: false, error: 'markdown: file changed on disk', conflict: true }
      }
      const text = prepared?.text ?? request.text
      state.watcher.beginOwnWrite()
      try {
        await atomicWriteFile(target, Buffer.from(text, 'utf8'))
      } catch (error) {
        if (prepared) await rollbackPreparedSaveAsAssets(prepared).catch(() => {})
        throw error
      } finally {
        await state.watcher.endOwnWrite(target)
      }
      state.path = target
      const pendingNames = prepared
        ? prepared.created.map((record) => record.name)
        : current && resolve(current) === resolve(target)
          ? pending
          : []
      const reconciled = await reconcileOwnedAssets(target, prepared?.imageSources ?? sources, {
        pendingNames,
      })
      if (reconciled.errors.length)
        console.warn('[markdown] asset reconciliation incomplete:', reconciled.errors)
      if (request.mode === 'saveAs' && current && resolve(current) !== resolve(target)) {
        const resolved = await resolveSourcePendingAfterSaveAs(current, pending)
        if (resolved.errors.length)
          console.warn('[markdown] source asset reconciliation incomplete:', resolved.errors)
      }
      options.library.recordRecentFile(target)
      await options.onSaved?.(context, target, current)
      return {
        ok: true,
        path: target,
        ...(prepared?.rewrites.length
          ? { imageRewrites: prepared.rewrites, writtenText: text }
          : {}),
      }
    })
  }

  core.register(MARKDOWN_CHANNELS.consumePending, (_params, context) => {
    const path = session(context).path
    if (path) warmWikiIndex(options.defaultSaveDir())
    return path
  })
  core.register(
    MARKDOWN_CHANNELS.consumeHeadlessExport,
    (_params, context) => context.headlessExport?.editor === 'markdown'
      ? context.headlessExport.takeOutputPath()
      : options.consumeHeadlessExport?.(context) ?? null,
  )
  core.register(MARKDOWN_CHANNELS.readFile, async (params, context) => {
    if (typeof params !== 'string')
      throw new ApiError('invalid-argument', 'Expected a Markdown path')
    const state = session(context)
    const allowed =
      context.transport === 'electron'
        ? options.canReadPath?.(context, params) === true
        : state.path === params
    if (!allowed) throw new ApiError('permission-denied', 'markdown: path not granted to this view')
    const text = await readFile(params, 'utf8')
    if (state.path !== params) {
      state.path = params
      if (state.ownsWatcher) state.ready = state.watcher.watch(params)
    }
    return text
  })
  core.register(MARKDOWN_CHANNELS.ackFileChangedOnDisk, async (_params, context) =>
    session(context).watcher.acknowledge(),
  )
  core.register(MARKDOWN_CHANNELS.resolveWikiLinks, async (request) => {
    const value = request as { fromPath?: unknown; targets?: unknown }
    const fromPath = typeof value?.fromPath === 'string' ? value.fromPath : ''
    const targets = Array.isArray(value?.targets)
      ? value.targets.filter((target): target is string => typeof target === 'string')
      : []
    return Object.fromEntries(
      await resolveWikiLinks(targets, { fromPath, root: options.defaultSaveDir() }, vaultFs),
    )
  })
  core.register(MARKDOWN_CHANNELS.rememberWikiFragment, (params) => {
    const [path, fragment] = Array.isArray(params) ? params : []
    if (typeof path === 'string' && typeof fragment === 'string')
      rememberWikiFragment(path, fragment)
  })
  core.register(MARKDOWN_CHANNELS.takeWikiFragment, (path) =>
    typeof path === 'string' ? takeWikiFragment(path) : '',
  )
  core.register(MARKDOWN_CHANNELS.listWikiNotes, () =>
    listWikiNotes(options.defaultSaveDir(), vaultFs),
  )
  core.register(MARKDOWN_CHANNELS.wikiHeads, (request) => {
    const value = request as { target?: unknown; fromPath?: unknown }
    return wikiHeads(
      typeof value?.target === 'string' ? value.target : '',
      typeof value?.fromPath === 'string' ? value.fromPath : '',
      options.defaultSaveDir(),
    )
  })
  core.register(
    MARKDOWN_CHANNELS.createWikiNote,
    async (request, context): Promise<WikiCreateNoteResult> => {
      const target = (request as { target?: unknown })?.target
      if (typeof target !== 'string' || !target) return { ok: false }
      const path = session(context).path
      const made = await createWikiNote(target, {
        root: options.defaultSaveDir(),
        fromDir: path ? dirname(path) : '',
      }).catch(() => null)
      return made ? { ok: true, ...made } : { ok: false }
    },
  )
  core.register(MARKDOWN_CHANNELS.wikiBacklinks, (path) =>
    typeof path === 'string' ? wikiBacklinks(options.defaultSaveDir(), path, nodeVaultFs()) : [],
  )
  core.register(MARKDOWN_CHANNELS.wikiGraph, () =>
    wikiGraph(options.defaultSaveDir(), nodeVaultFs()),
  )
  core.register(MARKDOWN_CHANNELS.wikiTags, () => wikiTags(options.defaultSaveDir(), nodeVaultFs()))
  core.register(MARKDOWN_CHANNELS.save, async (request, context) => {
    let result: SaveMarkdownResult
    try {
      result = await save(context, request as SaveMarkdownRequest)
    } catch (error) {
      result = { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
    options.onSaveResult?.(context, result)
    return result
  })
  core.register('markdown:discard-pending-assets', (_params, context) => {
    const path = session(context).path
    return path ? discardPendingOwnedAssets(path) : { deleted: [], preserved: [], errors: [] }
  })
  core.register(MARKDOWN_CHANNELS.pickImage, async (_params, context) => {
    const state = session(context)
    return serial(state, async () => {
      if (!state.path) return null
      const text = labels()
      const picked = await context.dialog?.showOpenDialog({
        title: text.pickImage,
        filters: [{ name: text.imageFilter, extensions: EXPORT_IMAGE_EXTS }],
        properties: ['openFile'],
      })
      return picked && !picked.canceled && picked.filePaths[0] && !state.closed
        ? copyImageIntoOwnedAssets(state.path, picked.filePaths[0])
        : null
    })
  })
  core.register(MARKDOWN_CHANNELS.saveImage, (params, context) => {
    const state = session(context)
    const data = params as { base64?: unknown; ext?: unknown }
    const ext = String(data?.ext ?? '').toLowerCase()
    if (
      typeof data?.base64 !== 'string' ||
      !data.base64 ||
      !EXPORT_IMAGE_EXTS.includes(ext) ||
      data.base64.length > Math.ceil(MAX_PASTED_IMAGE_BYTES / 3) * 4
    )
      return null
    const bytes = Buffer.from(data.base64, 'base64')
    return serial(state, async () =>
      state.path ? writeImageIntoOwnedAssets(state.path, 'image.' + ext, bytes) : null,
    )
  })
  core.register(MARKDOWN_CHANNELS.aiGenerateImage, (params, context) => {
    const operation = params as { prompt?: unknown; aspectRatio?: unknown }
    return generateImageTool(
      join(options.userDataDir, 'ai-settings.json'),
      {
        prompt: String(operation?.prompt ?? ''),
        aspectRatio: operation?.aspectRatio ? String(operation.aspectRatio) : undefined,
      },
      { mediaRoots: documentMediaRoots(session(context).path, undefined) },
    )
  })
  core.register(MARKDOWN_CHANNELS.getImageHost, () =>
    normalizeImageHostConfig(readAppSettings(settingsPath).imageHost ?? null),
  )
  core.register(MARKDOWN_CHANNELS.setImageHost, (config) => {
    const normalized = normalizeImageHostConfig(config)
    if (normalized === null && config !== null) return null
    writeAppSetting(settingsPath, 'imageHost', normalized)
    return normalized
  })
  core.register(MARKDOWN_CHANNELS.getMarkdownTheme, () =>
    normalizeMarkdownTheme(readAppSettings(settingsPath).markdownTheme),
  )
  core.register(MARKDOWN_CHANNELS.setMarkdownTheme, (theme) => {
    const normalized = normalizeMarkdownTheme(theme)
    writeAppSetting(settingsPath, 'markdownTheme', normalized)
    return normalized
  })
  core.register(MARKDOWN_CHANNELS.getMarkdownPageSize, () =>
    normalizeMarkdownPageSize(readAppSettings(settingsPath).markdownPageSize),
  )
  core.register(MARKDOWN_CHANNELS.setMarkdownPageSize, (size) => {
    const normalized = normalizeMarkdownPageSize(size)
    writeAppSetting(settingsPath, 'markdownPageSize', normalized)
    return normalized
  })
  core.register(MARKDOWN_CHANNELS.uploadImage, async (params) => {
    const data = params as { base64?: unknown; ext?: unknown }
    const ext = String(data?.ext ?? '').toLowerCase()
    if (!EXPORT_IMAGE_EXTS.includes(ext)) return { ok: false, error: 'unsupported image type' }
    if (typeof data?.base64 !== 'string' || !data.base64)
      return { ok: false, error: 'missing image data' }
    if (data.base64.length > Math.ceil(MAX_PASTED_IMAGE_BYTES / 3) * 4)
      return { ok: false, error: 'image too large' }
    const config = normalizeImageHostConfig(readAppSettings(settingsPath).imageHost ?? null)
    if (!isImageHostUsable(config)) return { ok: false, error: 'no usable image host configured' }
    return uploadImageToHost(config!, { bytes: Buffer.from(data.base64, 'base64'), ext })
  })
  core.register(MARKDOWN_CHANNELS.readImage, (src, context) => readImage(context, src))
  core.register(MARKDOWN_CHANNELS.saveImageAs, async (src, context) => {
    if (typeof src !== 'string') return { ok: false }
    let image: ImageData | null = null
    let authoredUrl = src
    try {
      if (src.startsWith('data:')) {
        const data = decodeDataUrl(src)
        const mime = data && remoteExportImageMime(data.bytes, data.mime, '')
        if (data && mime) image = { base64: data.bytes.toString('base64'), mime }
      } else if (src.startsWith('md-asset:')) {
        let target = decodeURIComponent(new URL(src).pathname)
        if (/^\/[a-zA-Z]:\//.test(target)) target = target.slice(1)
        const asset = await readAsset(target)
        if (asset)
          image = {
            base64: Buffer.from(asset.bytes).toString('base64'),
            mime: asset.mime as ImageData['mime'],
          }
      } else {
        if (src.startsWith('md-remote:///'))
          authoredUrl = decodeURIComponent(src.slice('md-remote:///'.length))
        image = await readImage(context, authoredUrl)
      }
    } catch {
      return { ok: false }
    }
    if (!image) return { ok: false }
    const picked = await context.dialog?.showSaveDialog({
      title: labels().saveImage,
      defaultPath: join(options.defaultSaveDir(), suggestImageFileName(authoredUrl, image.mime)),
    })
    if (!picked || picked.canceled || !picked.filePath) return { ok: true, canceled: true }
    await atomicWriteFile(picked.filePath, Buffer.from(image.base64, 'base64'))
    return { ok: true, path: picked.filePath }
  })

  async function exportPath(
    context: ApiContext,
    name: string,
    extension: string,
    outPath?: string,
  ) {
    const job = context.headlessExport
    if (job) {
      return job.editor === 'markdown' && job.format === extension && job.outputPath === outPath
        ? job.outputPath : null
    }
    if (options.headless?.() && outPath) return outPath
    const safeName = fileNameStem(name) || labels().untitledFile
    const picked = await context.dialog?.showSaveDialog({
      defaultPath: join(options.defaultSaveDir(), safeName + '.' + extension),
      filters: [{ name: extension.toUpperCase(), extensions: [extension] }],
    })
    return picked && !picked.canceled ? (picked.filePath ?? null) : null
  }
  async function exportDocument(
    context: ApiContext,
    request: ExportDocxRequest | ExportPdfRequest,
    kind: 'docx' | 'pdf',
  ): Promise<ExportResult> {
    try {
      if (kind === 'docx') {
        const value = request as ExportDocxRequest
        if (typeof value?.base64 !== 'string' || !value.base64)
          return { ok: false, error: 'markdown: bad export request' }
        const bytes = Buffer.from(value.base64, 'base64')
        if (value.mode === 'openInDocs') {
          conversionSession ??= createMarkdownConversionSession(
            join(options.userDataDir, 'markdown-conversions'),
          )
          const target = await writeMarkdownConversion(
            await conversionSession,
            fileNameStem(value.suggestedName) || labels().untitledFile,
            bytes,
          )
          options.onExported?.(context, target, 'docs')
          return { ok: true, path: target }
        }
        const target = await exportPath(context, value.suggestedName, 'docx')
        if (!target) return { ok: true, canceled: true }
        await atomicWriteFile(target, bytes)
        return { ok: true, path: target }
      }
      const value = request as ExportPdfRequest
      if (typeof value?.html !== 'string' || !value.html)
        return { ok: false, error: 'markdown: bad export request' }
      const target = await exportPath(context, value.suggestedName, 'pdf', value.outPath)
      if (!target) return { ok: true, canceled: true }
      if (!options.printHtmlPdf) throw new Error('HTML printing is unavailable')
      await atomicWriteFile(
        target,
        await options.printHtmlPdf(value.html, sheetFromRequest(value.pageSize)),
      )
      if (!context.headlessExport) options.onExported?.(context, target, 'pdf')
      return { ok: true, path: target }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  }
  core.register(MARKDOWN_CHANNELS.exportDocx, (request, context) =>
    exportDocument(context, request as ExportDocxRequest, 'docx'),
  )
  core.register(MARKDOWN_CHANNELS.exportPdf, (request, context) =>
    exportDocument(context, request as ExportPdfRequest, 'pdf'),
  )
  core.register(
    MARKDOWN_CHANNELS.prepareImageExport,
    async (params, context): Promise<ImageExportPreparation> => {
      const request = params as ExportPdfRequest
      if (typeof request?.html !== 'string' || !request.html)
        return { ok: false, error: 'Empty document' }
      const state = session(context)
      let id: string | undefined
      try {
        const picked = await context.dialog?.showOpenDialog({
          defaultPath: options.defaultSaveDir(),
          properties: ['openDirectory', 'createDirectory'],
        })
        if (!picked || picked.canceled || !picked.filePaths[0]) return { ok: true, canceled: true }
        if (!options.printHtmlPdf) throw new Error('HTML printing is unavailable')
        id = await imageExports.start(
          state.owner,
          picked.filePaths[0],
          String(request.suggestedName || labels().untitledFile),
        )
        const pdf = await options.printHtmlPdf(request.html)
        if (state.closed) throw new Error('Document closed during export')
        return { ok: true, id, pdfBase64: pdf.toString('base64') }
      } catch (error) {
        if (id) await imageExports.finish(state.owner, id, false).catch(() => {})
        return { ok: false, error: error instanceof Error ? error.message : String(error) }
      }
    },
  )
  core.register(MARKDOWN_CHANNELS.writeExportImage, async (params, context) => {
    const [id, page, base64] = Array.isArray(params) ? params : []
    try {
      if (typeof id !== 'string' || typeof page !== 'number' || typeof base64 !== 'string') {
        throw new Error('markdown: bad image export page')
      }
      await imageExports.write(session(context).owner, id, page, base64)
      return { ok: true }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })
  core.register(
    MARKDOWN_CHANNELS.finishImageExport,
    async (params, context): Promise<ExportResult> => {
      const [id, success] = Array.isArray(params) ? params : []
      try {
        if (typeof id !== 'string') throw new Error('markdown: bad image export session')
        const path = await imageExports.finish(session(context).owner, id, success === true)
        if (!path) return { ok: true, canceled: true }
        options.onExported?.(context, path, 'images')
        return { ok: true, path }
      } catch (error) {
        return { ok: false, error: error instanceof Error ? error.message : String(error) }
      }
    },
  )

  async function readAsset(target: string): Promise<{ bytes: Uint8Array; mime: string } | null> {
    target = resolve(target)
    const mime = EXPORT_IMAGE_MIME_BY_EXT[extname(target).toLowerCase()]
    if (!mime) return null
    let served: string | null = null
    const documents = new Set([
      ...[...sessions.values()].flatMap((state) => (state.path ? [state.path] : [])),
      ...(options.openedPaths?.() ?? []),
    ])
    for (const path of documents) {
      if (!isInDocDir(target, resolve(dirname(path)))) continue
      served = await resolveSafeRelativeImagePath(path, relative(dirname(path), target))
      if (served) break
    }
    served ??= await resolveSafeVaultImagePath(options.defaultSaveDir(), target)
    if (!served) return null
    try {
      return { bytes: await readFile(served), mime }
    } catch {
      return null
    }
  }
  core.register('markdown:read-asset', (target) =>
    typeof target === 'string' ? readAsset(target) : null,
  )
  core.register('markdown:read-remote-image', (url) =>
    typeof url === 'string' ? downloadRemoteImage(url) : null,
  )

  return {
    readAsset,
    async close(): Promise<void> {
      await Promise.all(
        [...sessions.values()].map(async (state) => {
          state.closed = true
          await state.pending
          if (state.ownsWatcher) state.watcher.dispose()
          await imageExports.dispose(state.owner)
        }),
      )
      sessions.clear()
    },
  }
}
