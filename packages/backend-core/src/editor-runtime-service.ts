import { moveFile as moveDocsFile, renamedDocPath as renamedDocsPath } from './doc-move'
import { sanitizeKeyOverrides as normalizeKeys } from '@genoffice/api-contract/docs-keybindings'
import {registerRemoteImageService} from './remote-image-service'
import { createHash, randomUUID } from 'node:crypto'
import {
  readFile,
  readdir,
  rename,
  stat,
  mkdir,
  unlink,
  writeFile,
} from 'node:fs/promises'
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { runDocumentCreator } from './document-creation'
import { renderAltChunk, type HtmlDocxHost } from './html-docx-conversion'
import { DOCX_MAX_BYTES, prepareDocumentForOpen } from './docs-import'
import { OPENABLE_DOC_EXTENSIONS, isOpenableDocPath, API_METHODS, type ApiContext } from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { registerDocsImageCopyService } from './docs-image-copy'
import { atomicWriteFile } from './atomic-write'
import { archiveOriginalDocument } from './docx-originals'
import {
  adoptLazyMediaHashes,
  forgetLazyMediaOwner,
  materializeLazyDocx,
  moveLazyMediaSource,
  openLazyDocx,
  pointLazyMediaAt,
  readLazyMedia,
} from './docx-lazy-media'
import {
  currentDocPasswordIntentRevision,
  commitDocPasswordSave,
  decryptDocx as decryptOoxml,
  discardDocPasswordIntents,
  encryptDocx as encryptOoxml,
  forgetDocPasswords,
  isEncryptedDocx as isEncryptedOoxml,
  markDiskEncrypted,
  docPasswordFor,
  renameDocPassword,
  prepareRecoveryDocx,
  rememberDocPassword,
  setDocPassword,
  snapshotDocPassword,
} from './docx-encryption'
import type { LibraryStore } from './library'
import { rendererStateKey } from './renderer-state-key'
import { registerZoteroCommandService } from './zotero-command-service'
import { zoteroAvailable } from './zotero-detect'
import {
  listZoteroCollectionItems,
  listZoteroCollections,
  searchZoteroItems,
  zoteroCiteData,
} from './zotero-local-api'
import {
  configureMetricsCache,
  familyAliases,
  familyVerticalMetrics,
} from '@genoffice/font-metrics'
import { buildThmx, readThemeFileXml, templateThumbnail } from '@genoffice/docx-engine'
import {
  MERGE_DATA_SOURCE_EXTENSIONS,
  mergeOutputFileName,
  mergeOutputPath,
  readMergeDataSource,
} from './docx-merge'
import { linkSourcePath } from './link-source'
import { analyzeMediaTool, documentMediaRoots, generateImageTool } from '@genoffice/ai-search'
import {
  fetchRemoteImage,
  MAX_REMOTE_IMAGE_BYTES,
  readBodyCapped,
} from '@genoffice/electron-utils/remote-image'
import { tmpdir } from 'node:os'
import { registerDocsFileService, type DocsFileHostOptions } from './docs-file-service'

const DOCS_RECOVERY_DIR = 'docs-autosave'
const DOCS_GALLERY_LIMIT = 200
const DOCS_THEME_EXT = /\.thmx$/i
const DOCS_TEMPLATE_EXT = /\.(dotx|dotm|dot|docx)$/i
const DOCS_TEMPLATE_THUMBNAIL_LIMIT = 2 * 1024 * 1024
const DOCS_LINK_PICTURE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
}
const DOCS_IMAGE_EXTENSION_BY_MIME: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/webp': 'webp',
  'image/bmp': 'bmp',
  'image/svg+xml': 'svg',
  'image/avif': 'avif',
  'image/tiff': 'tif',
}

export interface EditorRuntimeServiceOptions {
  library: LibraryStore
  userDataDir: string
  defaultSaveDir: () => string
  authorName: () => string
  createDocument?: (request: unknown, context: ApiContext) => Promise<unknown>
  htmlDocx?: HtmlDocxHost
  uniquePath: (dir: string, fileName: string) => string
  isTrustedSheetsRenderer?: (senderId: number) => boolean
  canOpenDocsPath?: (senderId: number, filePath: string) => boolean
  consumeDocsPendingOpen?: (senderId: number) => string | {bytes: Uint8Array} | null
  openDocsResultTab?: (bytes: Uint8Array) => void
  canDocsWritePath?: (senderId: number, filePath: string) => boolean
  isDocsRendererTornDown?: (senderId: number) => boolean
  consumeDocsNewBlank?: (senderId: number) => boolean
  consumeDocsAiContent?: (senderId: number) => unknown
  consumeDocsHeadlessExport?: (senderId: number) => unknown
  detachedWindowCount?: () => number
  systemLocale?: () => string
  onFileOpened?: (path: string) => void
  openLinkSource?: (path: string, context: ApiContext) => Promise<boolean> | boolean
  docsSaveImageDialog?: (context: ApiContext, fileName: string) => Promise<string | null>
  onDocsOpened?: (context: ApiContext, document: DocsOpenedDocument) => void | Promise<void>
  shouldArchiveOriginal?: (path: string) => boolean
  docsSaveAsDialogOptions?: () => {
    title: string
    filters: Array<{ name: string; extensions: string[] }>
  }
  docsSaveAsExportFormat?: (filePath: string) => string | null
  onDocsExportSelected?: (
    context: ApiContext,
    filePath: string,
    format: string,
  ) => boolean | Promise<boolean>
  onDocsSaved?: (
    context: ApiContext,
    document: DocsOpenedDocument,
  ) => string | void | Promise<string | void>
  externalChangePrompt?: () => {
    message: string
    detail: string
    overwrite: string
    cancel: string
  }
  recoveryPrompt?: (diskNewer: boolean) => {
    title: string
    message: string
    detail: string
    restore: string
    discard: string
  }
  onDocsKeyOverridesChanged?: (value: Record<string, string[]>, context: ApiContext) => void
  onDocsFileMoved?: (context: ApiContext, oldPath: string, newPath: string) => void
  docsDialogLabels?: () => {
    openDocument?: string
    saveAs?: string
    moveDocument?: string
    chooseDataSource?: string
    chooseExportFolder?: string
    insertImage?: string
    filterWord?: string
    filterTheme?: string
    filterImages?: string
    filterMergeDataSource?: string
  }
  canDocsSaveToPath?: (context: ApiContext, filePath: string) => boolean
  docsFiles?: DocsFileHostOptions
}

export interface DocsOpenedDocument {
  path: string
  hash: string
  encrypted: boolean
}

export interface EditorRuntimeController {
  discardRecovery(context: ApiContext, filePath: string): Promise<void>
  openDocsDocument(context: ApiContext, filePath: string, password?: string): Promise<unknown>
  adoptDocsOpenedDocument(context: ApiContext, document: DocsOpenedDocument): void
  closeRenderer(context: ApiContext, discardRecovery?:boolean): void
  renameDocsOpenedDocument(context: ApiContext, oldPath: string, newPath: string): void
}

interface OpenDocumentState {
  path: string
  hash: string
  encrypted: boolean
  password?: string
}

interface RendererState {
  context:ApiContext
  launchUrl: string
  docsNewBlank: boolean
  sheetsNewBlank: boolean
  pendingDecryptPath: string | null
  newDocumentPassword: string | null
  activeDocsPath: string | null
  documents: Map<string, OpenDocumentState>
}

function toBytes(value: unknown): Buffer | null {
  if (Buffer.isBuffer(value)) return value
  if (value instanceof ArrayBuffer) return Buffer.from(value)
  if (ArrayBuffer.isView(value)) {
    return Buffer.from(value.buffer, value.byteOffset, value.byteLength)
  }
  return null
}

function hashBytes(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex')
}

function launchUrl(ctx: ApiContext): URL | null {
  const value = ctx.meta?.url
  if (typeof value !== 'string') return null
  try {
    return new URL(value, 'http://localhost')
  } catch {
    return null
  }
}

function recoveryPath(userDataDir: string, filePath: string): string {
  const key = createHash('sha1').update(filePath).digest('hex').slice(0, 16)
  return join(userDataDir, DOCS_RECOVERY_DIR, key + '.docx')
}





function toDataUrl(bytes: Uint8Array, ctx: ApiContext): string {
  if (ctx.handoffBytes) return ctx.handoffBytes(bytes)
  return (
    'data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,' +
    Buffer.from(bytes).toString('base64')
  )
}

function decodeOpenParams(params: unknown): [string, string] | null {
  if (!Array.isArray(params) || typeof params[0] !== 'string' || typeof params[1] !== 'string') {
    return null
  }
  return [params[0], params[1]]
}

function decodeSaveParams(params: unknown): [string, Buffer, boolean] | null {
  if (!Array.isArray(params) || typeof params[0] !== 'string') return null
  const bytes = toBytes(params[1])
  if (!bytes) return null
  return [params[0], bytes, params[2] === true]
}

function decodeNewSaveParams(params: unknown): [string, Buffer] | null {
  if (!Array.isArray(params) || typeof params[0] !== 'string') return null
  const bytes = toBytes(params[1])
  return bytes ? [params[0], bytes] : null
}

export function registerEditorRuntimeService(
  core: BackendCore,
  options: EditorRuntimeServiceOptions,
): EditorRuntimeController {
  registerDocsImageCopyService(core)
  const renderers = new Map<string, RendererState>()
  const docsLinkOffers = new Map<string, { rendererKey: string; path: string }>()
  const docsLinkMarkWaiters = new Map<
    string,
    { rendererKey: string; finish: (bookmark: string | null) => void }
  >()
  const attachedSignals = new WeakSet<AbortSignal>()
  const recoveryEpochs = new Map<string, number>()
  const files = registerDocsFileService(core, {
    userDataDir: options.userDataDir,
    ...options.docsFiles,
  })
  core.register(
    'docs:create-document',
    (params,context)=>runDocumentCreator(options.createDocument,params,context),
  )
  core.register('docs:altchunk-html-to-docx', (params, context) =>
    renderAltChunk(options.htmlDocx, params, context.signal),
  )
  configureMetricsCache(join(options.userDataDir, 'font-metrics'))

  const closeRenderer = (ctx: ApiContext, discardRecovery=false): void => {
    files.closeRenderer(ctx)
    const key = rendererStateKey(ctx)
    if (key === null) return
    for (const [token, offer] of docsLinkOffers) {
      if (offer.rendererKey === key) docsLinkOffers.delete(token)
    }
    for (const [token, waiter] of docsLinkMarkWaiters) {
      if (waiter.rendererKey === key) waiter.finish(null)
    }
    if(discardRecovery){
      for(const filePath of renderers.get(key)?.documents.keys()??[])void invalidateRecoveryCopy(filePath)
    }
    renderers.delete(key)
    forgetDocPasswords(key)
    forgetLazyMediaOwner(key)
  }

  const bindRendererSignal = (ctx: ApiContext, key: string): void => {
    const signal = ctx.signal
    if (!signal || attachedSignals.has(signal)) return
    attachedSignals.add(signal)
    const cleanup = () => {
      for (const [token, offer] of docsLinkOffers) {
        if (offer.rendererKey === key) docsLinkOffers.delete(token)
      }
      for (const [token, waiter] of docsLinkMarkWaiters) {
        if (waiter.rendererKey === key) waiter.finish(null)
      }
      renderers.delete(key)
      forgetDocPasswords(key)
      forgetLazyMediaOwner(key)
    }
    if (signal.aborted) cleanup()
    else signal.addEventListener('abort', cleanup, { once: true })
  }

  const rendererState = (ctx: ApiContext): RendererState => {
    const key = rendererStateKey(ctx)
    if (key === null || ctx.signal?.aborted) {
      const url = launchUrl(ctx)
      const isNew = url?.searchParams.get('new') === '1'
      const isDocsRenderer = url?.hostname === 'docs' || url?.pathname.startsWith('/docs/') === true
      const isSheetsRenderer =
        url?.hostname === 'sheets' || url?.pathname.startsWith('/sheets/') === true
      return {
        context:ctx,
        launchUrl: url?.toString() ?? '/',
        docsNewBlank: isDocsRenderer && isNew,
        sheetsNewBlank: isSheetsRenderer && isNew,
        pendingDecryptPath: null,
        newDocumentPassword: null,
        activeDocsPath: null,
        documents: new Map(),
      }
    }
    bindRendererSignal(ctx, key)
    const existing = renderers.get(key)
    if (existing) return existing
    const url = launchUrl(ctx)
    const isNew = url?.searchParams.get('new') === '1'
    const isDocsRenderer = url?.hostname === 'docs' || url?.pathname.startsWith('/docs/') === true
    const isSheetsRenderer =
      url?.hostname === 'sheets' || url?.pathname.startsWith('/sheets/') === true
    const created: RendererState = {
      context:ctx,
      launchUrl: url?.toString() ?? '/',
      docsNewBlank: isDocsRenderer && isNew,
      sheetsNewBlank: isSheetsRenderer && isNew,
      pendingDecryptPath: null,
      newDocumentPassword: null,
      activeDocsPath: null,
      documents: new Map(),
    }
    renderers.set(key, created)
    return created
  }

  const adoptDocsOpenedDocument = (ctx: ApiContext, document: DocsOpenedDocument): void => {
    const key = rendererStateKey(ctx)
    if (key === null || ctx.signal?.aborted) return
    const filePath = resolve(document.path)
    if (!canWriteDocsPath(ctx, document.path)) return
    const state = rendererState(ctx)
    const password = docPasswordFor(key, filePath)
    state.documents.set(filePath, {
      path: filePath,
      hash: document.hash,
      encrypted: document.encrypted,
      ...(password ? { password } : {}),
    })
    state.activeDocsPath = filePath
  }

  const renameDocsOpenedDocument = (ctx: ApiContext, oldPath: string, newPath: string): void => {
    const state = renderers.get(rendererStateKey(ctx) ?? '')
    if (!state) return
    const oldFullPath = resolve(oldPath)
    const newFullPath = resolve(newPath)
    if (oldFullPath === newFullPath) return
    const opened = state.documents.get(oldFullPath)
    if (!opened) return
    state.documents.delete(oldFullPath)
    state.documents.set(newFullPath, { ...opened, path: newFullPath })
    if (state.activeDocsPath === oldFullPath) state.activeDocsPath = newFullPath
    const key = rendererStateKey(ctx)
    if (key !== null) renameDocPassword(key, oldFullPath, newFullPath)
    moveLazyMediaSource(oldFullPath, newFullPath)
  }

  core.paths.observe(function* (){
    for(const {context,documents} of renderers.values()){
      if(context.transport==='electron')continue
      for(const path of documents.keys())yield {path,move:(target:string)=>{
        renameDocsOpenedDocument(context,path,target)
        context.emit?.('docs:renamed',{oldPath:path,newPath:target})
      }}
    }
  })

  const invalidateRecoveryCopy = async (filePath: string): Promise<void> => {
    recoveryEpochs.set(filePath, (recoveryEpochs.get(filePath) ?? 0) + 1)
    await unlink(recoveryPath(options.userDataDir, filePath)).catch(() => {})
  }

  const canWriteDocsPath = (ctx: ApiContext, filePath: string): boolean =>
    ctx.transport !== 'electron' ||
    (typeof ctx.senderId === 'number' &&
      options.isDocsRendererTornDown?.(ctx.senderId) !== true &&
      options.canDocsWritePath?.(ctx.senderId, filePath) === true)

  const openDocx = async (
    filePath: string,
    state: RendererState,
    ctx: ApiContext,
    password?: string,
  ): Promise<unknown> => {
    const fullPath = resolve(filePath)
    if (!isAbsolute(filePath) || extname(fullPath).toLowerCase() !== '.docx') return null
    const info = await stat(fullPath).catch(() => null)
    if (!info?.isFile()) return null
    const key = rendererStateKey(ctx)
    const lazy = key ? await openLazyDocx(fullPath, key) : null
    if ((lazy?.bytes.length ?? info.size) > DOCX_MAX_BYTES) {
      throw new Error('document exceeds the 512 MB limit')
    }
    const original = lazy?.bytes ?? (await readFile(fullPath))
    const originalHash = lazy?.hash ?? hashBytes(original)
    if (ctx.signal?.aborted) {
      if (key !== null) forgetLazyMediaOwner(key)
      return null
    }
    const encrypted = isEncryptedOoxml(original)
    let documentBytes = original
    if (encrypted) {
      if (!password) {
        state.pendingDecryptPath = fullPath
        return { needsPassword: true, path: fullPath, name: basename(fullPath) }
      }
      documentBytes = Buffer.from(await decryptOoxml(original, password))
    }
    if (ctx.signal?.aborted) return null
    if (options.shouldArchiveOriginal?.(fullPath) !== false) {
      await archiveOriginalDocument(
        fullPath,
        originalHash,
        info.size,
        options.userDataDir,
        original,
      )
    }
    const recovery = recoveryPath(options.userDataDir, fullPath)
    let recovered = false
    if (ctx.dialog) {
      const recoveryInfo = await stat(recovery).catch(() => null)
      if (recoveryInfo?.isFile()) {
        const diskNewer = recoveryInfo.mtimeMs < info.mtimeMs
        const prompt = options.recoveryPrompt?.(diskNewer) ?? {
          title: 'Recovery copy found',
          message: 'Restore the recovery copy?',
          detail: diskNewer
            ? 'The file on disk is newer than the recovery copy.'
            : 'A recovery copy contains unsaved document changes.',
          restore: 'Restore',
          discard: 'Discard',
        }
        const choice = await ctx.dialog.showMessageBox({
          type: 'question',
          title: prompt.title,
          message: prompt.message,
          detail: prompt.detail,
          buttons: [prompt.restore, prompt.discard],
          defaultId: 0,
          cancelId: 1,
        })
        if (ctx.signal?.aborted) return null
        if (choice.response === 0) {
          const recoveryBytes = await readFile(recovery).catch(() => null)
          if (recoveryBytes) {
            try {
              documentBytes = encrypted
                ? Buffer.from(await decryptOoxml(recoveryBytes, password ?? ''))
                : recoveryBytes
              recovered = true
            } catch {
              documentBytes = encrypted
                ? Buffer.from(await decryptOoxml(original, password ?? ''))
                : original
            }
          }
        } else {
          await unlink(recovery).catch(() => {})
        }
      }
    }
    if (ctx.signal?.aborted) return null
    state.pendingDecryptPath = null
    state.documents.set(fullPath, {
      path: fullPath,
      hash: originalHash,
      encrypted,
      ...(password ? { password } : {}),
    })
    state.activeDocsPath = fullPath
    if (key !== null) {
      rememberDocPassword(key, fullPath, password ?? null)
      markDiskEncrypted(key, fullPath, encrypted)
      if (recovered) await adoptLazyMediaHashes(documentBytes, fullPath, key)
    }
    if (!ctx.headlessExport) {
      options.library.recordRecentFile(fullPath)
      options.onFileOpened?.(fullPath)
      await options.onDocsOpened?.(ctx, { path: fullPath, hash: originalHash, encrypted })
    }
    return {
      path: fullPath,
      name: basename(fullPath),
      dataUrl: toDataUrl(documentBytes, ctx),
      hash: originalHash,
      encrypted,
      recovered: recovered || undefined,
    }
  }

  const openSelected = async (ctx:ApiContext, filePath:string) => {
    if (!isAbsolute(filePath) || !isOpenableDocPath(filePath) || ctx.signal?.aborted) return null
    const prepared = await prepareDocumentForOpen(filePath,options.userDataDir,ctx)
    if (!prepared || ctx.signal?.aborted) return null
    return openDocx(prepared, rendererState(ctx),ctx)
  }

  // Bytes stay in the host's bounded handoff store. A URL supplied by a
  // renderer is never used as the source of an unsaved comparison document.
  const results = new Map<string, { dataUrl: string; expires: number }>()
  const resultDocument = (dataUrl: string) => ({
    path: '', name: '', dataUrl, hash: '', template: true, unsaved: true,
  })
  core.register('docs:open-result-tab', (bytes, ctx) => {
    if (!(bytes instanceof Uint8Array) || !bytes.byteLength || bytes.byteLength > DOCX_MAX_BYTES || ctx.signal?.aborted) return
    if (ctx.transport === 'electron' && options.openDocsResultTab) {
      options.openDocsResultTab(bytes)
      return
    }
    if (!ctx.editor?.openDocsResult || !ctx.handoffBytes) {
      throw new Error('Opening a result document requires an editor host.')
    }
    const ticket = randomUUID()
    const oldest = results.keys().next().value
    if (results.size >= 8 && oldest) results.delete(oldest)
    results.set(ticket, { dataUrl: ctx.handoffBytes(bytes), expires: Date.now() + 60_000 })
    ctx.editor.openDocsResult(ticket)
  })

  core.register('docs:consume-pending-open', async (_params, ctx) => {
    if (ctx.transport === 'electron' && options.consumeDocsPendingOpen) {
      if (typeof ctx.senderId !== 'number') return null
      const pending = options.consumeDocsPendingOpen(ctx.senderId)
      if (!pending) return null
      if (typeof pending === 'string') return openSelected(ctx,pending)
      return resultDocument(toDataUrl(pending.bytes, ctx))
    }
    const state = rendererState(ctx)
    const url = new URL(state.launchUrl)
    const ticket = url.searchParams.get('result')
    if (ticket && url.pathname.startsWith('/docs/')) {
      const result = results.get(ticket)
      results.delete(ticket)
      return result && result.expires > Date.now() ? resultDocument(result.dataUrl) : null
    }
    const filePath = url.searchParams.get('path')
    if (!filePath || !url.pathname.startsWith('/docs/')) return null
    url.searchParams.delete('path')
    state.launchUrl = url.toString()
    return openSelected(ctx,filePath)
  })

  const openDocsDocument = (ctx: ApiContext, filePath: string, password?: string) =>
    openDocx(filePath, rendererState(ctx), ctx, password)

  const completeDocsSave = async (
    ctx: ApiContext,
    document: DocsOpenedDocument,
  ): Promise<string> => {
    const requestedPath = resolve(document.path)
    const savedPath = await options.onDocsSaved?.(ctx, { ...document, path: requestedPath })
    const finalPath =
      typeof savedPath === 'string' && savedPath ? resolve(savedPath) : requestedPath
    if (finalPath !== requestedPath) renameDocsOpenedDocument(ctx, requestedPath, finalPath)
    return finalPath
  }

  core.register('docs:consume-new-blank', (_params, ctx) => {
    const state = rendererState(ctx)
    const queuedNewBlank =
      ctx.transport === 'electron' && typeof ctx.senderId === 'number'
        ? options.consumeDocsNewBlank?.(ctx.senderId) === true
        : false
    const result = state.docsNewBlank || queuedNewBlank
    state.docsNewBlank = false
    return result
  })
  core.register('docs:consume-ai-doc-content', (_params, ctx) =>
    ctx.transport === 'electron' && typeof ctx.senderId === 'number'
      ? (options.consumeDocsAiContent?.(ctx.senderId) ?? null)
      : null,
  )
  core.register('docs:consume-headless-export', (_params, ctx) => {
    if (ctx.headlessExport?.editor === 'docs') {
      const outPath = ctx.headlessExport.takeOutputPath()
      return outPath ? { outPath, format: ctx.headlessExport.format } : null
    }
    return ctx.transport === 'electron' && typeof ctx.senderId === 'number'
      ? (options.consumeDocsHeadlessExport?.(ctx.senderId) ?? null)
      : null
  })
  core.register('docs:font-metrics', (family) =>
    typeof family === 'string' ? familyVerticalMetrics(family) : null,
  )
  core.register('docs:font-aliases', (rawNames) => {
    if (!Array.isArray(rawNames)) return {}
    const aliasesByFamily: Record<string, readonly string[]> = {}
    for (const raw of rawNames.slice(0, 512)) {
      if (typeof raw !== 'string' || raw.length === 0 || raw.length > 256) continue
      const aliases = familyAliases(raw)
      if (aliases.length) aliasesByFamily[raw] = aliases
    }
    return aliasesByFamily
  })
  core.register('docs:system-locale', (_params, ctx) =>
    ctx.transport === 'electron'
      ? (options.systemLocale?.() ?? Intl.DateTimeFormat().resolvedOptions().locale)
      : Intl.DateTimeFormat().resolvedOptions().locale,
  )

  const docsMediaRoots = (ctx: ApiContext): string[] =>
    documentMediaRoots(rendererState(ctx).activeDocsPath, join(tmpdir(), 'genoffice-pasted'))
  const aiSettingsPath = join(options.userDataDir, 'ai-settings.json')
  core.register('docs:analyze-media', async (params, ctx) => {
    const op =
      params !== null && typeof params === 'object' && !Array.isArray(params)
        ? (params as Record<string, unknown>)
        : {}
    const mediaUrls = Array.isArray(op.mediaUrls) ? op.mediaUrls.map(String).filter(Boolean) : []
    const resolved: string[] = []
    for (const url of mediaUrls) {
      const lazy = await readLazyMedia(url).catch(() => null)
      resolved.push(lazy ? 'data:' + lazy.mime + ';base64,' + lazy.body.toString('base64') : url)
    }
    return analyzeMediaTool(
      aiSettingsPath,
      { mediaUrls: resolved, requirements: String(op.requirements ?? '') },
      { mediaRoots: docsMediaRoots(ctx) },
    )
  })

  core.register('docs:ai-generate-image', (params, ctx) => {
    const op =
      params !== null && typeof params === 'object' && !Array.isArray(params)
        ? (params as Record<string, unknown>)
        : {}
    return generateImageTool(
      aiSettingsPath,
      {
        prompt: String(op.prompt ?? ''),
        aspectRatio: op.aspectRatio ? String(op.aspectRatio) : undefined,
      },
      { mediaRoots: docsMediaRoots(ctx) },
    )
  })

  registerRemoteImageService(core)

  core.register(API_METHODS.docsSaveImageAs, async (params, context) => {
    if (context.signal?.aborted) return { ok: false }
    if (
      typeof params !== 'string' ||
      !/^[a-z][a-z0-9+.-]*:/i.test(params) ||
      /^(file|blob|javascript|about):/i.test(params)
    ) {
      return { ok: false, error: 'unsupported image url' }
    }
    try {
      let bytes: Uint8Array
      let mime: string | null = null
      if (/^data:/i.test(params)) {
        const match = /^data:([^;,]*)(?:;([^,]*))?,([\s\S]*)$/i.exec(params)
        if (!match) return { ok: false, error: 'malformed or oversized data URL' }
        const payload = match[3] ?? ''
        if (payload.length > Math.ceil((MAX_REMOTE_IMAGE_BYTES * 4) / 3)) {
          return { ok: false, error: 'malformed or oversized data URL' }
        }
        mime = match[1] || null
        const isBase64 = (match[2] ?? '').toLowerCase().split(';').includes('base64')
        try {
          bytes = isBase64
            ? Buffer.from(payload, 'base64')
            : Buffer.from(decodeURIComponent(payload), 'utf8')
        } catch {
          return { ok: false, error: 'malformed or oversized data URL' }
        }
        if (bytes.byteLength > MAX_REMOTE_IMAGE_BYTES) {
          return { ok: false, error: 'malformed or oversized data URL' }
        }
      } else {
        const response = await fetchRemoteImage(params)
        if (context.signal?.aborted) return { ok: false }
        if (!response?.ok) return { ok: false, error: 'image fetch failed' }
        bytes = await readBodyCapped(response, MAX_REMOTE_IMAGE_BYTES)
        mime = response.headers.get('content-type')
      }

      let nameFromUrl = ''
      try {
        nameFromUrl = decodeURIComponent(new URL(params).pathname).split('/').pop() ?? ''
      } catch {
        // Use the MIME-derived fallback for malformed or opaque URL paths.
      }
      const hasImageName = /\.(png|jpe?g|gif|webp|bmp|svg|avif|tiff?)$/i.test(nameFromUrl)
      const mimeKey = (mime ?? '').split(';')[0]!.trim().toLowerCase()
      const fileName = hasImageName
        ? nameFromUrl
        : 'image.' + (DOCS_IMAGE_EXTENSION_BY_MIME[mimeKey] ?? 'png')
      const filePath = await options.docsSaveImageDialog?.(context, fileName)
      if (context.signal?.aborted || !filePath) return { ok: false }
      await writeFile(filePath, bytes)
      return { ok: true, path: filePath }
    } catch (error) {
      return { ok: false, error: String(error) }
    }
  })

  core.register('docs:open-decrypt', async (params, ctx) => {
    const parsed = decodeOpenParams(params)
    const state = rendererState(ctx)
    if (!parsed || resolve(parsed[0]) !== state.pendingDecryptPath) {
      return { ok: false, reason: 'error', error: 'docs: path not pending decrypt' }
    }
    try {
      const result = await openDocx(parsed[0], state, ctx, parsed[1])
      if (!result || 'needsPassword' in (result as object)) {
        return { ok: false, reason: 'error', error: 'unable to decrypt document' }
      }
      return { ok: true, result }
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      const reason =
        typeof error === 'object' && error !== null && 'reason' in error
          ? String((error as { reason: unknown }).reason)
          : 'error'
      return { ok: false, reason, error: message }
    }
  })

  core.register('docs:open', async (_params, ctx) => {
    if (!ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: options.docsDialogLabels?.().openDocument ?? 'Open document',
      properties: ['openFile'],
      filters: [{ name: options.docsDialogLabels?.().filterWord ?? 'Word documents', extensions: [...OPENABLE_DOC_EXTENSIONS] }],
    })
    if (selection.canceled || !selection.filePaths[0]) return null
    return openSelected(ctx,selection.filePaths[0])
  })

  core.register('docs:open-path', async (params, ctx) => {
    if (typeof params !== 'string') return null
    if (ctx.transport === 'electron' && (typeof ctx.senderId !== 'number' || !options.canOpenDocsPath?.(ctx.senderId,params))) return null
    return openSelected(ctx,params)
  })

  core.register('docs:set-password', (params, ctx) => {
    const values = Array.isArray(params) ? params : []
    const rawPath = values[0]
    const rawPassword = values[1]
    if (rawPath !== null && typeof rawPath !== 'string') return { ok: false }
    if (rawPassword !== null && (typeof rawPassword !== 'string' || rawPassword.length === 0)) {
      return { ok: false }
    }
    const path = rawPath as string | null
    const password = rawPassword as string | null
    const key = rendererStateKey(ctx)
    const state = rendererState(ctx)
    if (key === null) return { ok: false }
    if (ctx.transport === 'electron') {
      if (
        typeof ctx.senderId !== 'number' ||
        options.isDocsRendererTornDown?.(ctx.senderId) === true ||
        (path !== null && options.canDocsWritePath?.(ctx.senderId, path) !== true)
      ) {
        return { ok: false }
      }
    } else if (path !== null && !state.documents.has(resolve(path))) {
      return { ok: false }
    }

    setDocPassword(key, path, password)
    if (path !== null) {
      const opened = state.documents.get(resolve(path))
      if (opened) opened.password = password ?? undefined
    } else {
      state.newDocumentPassword = password
    }
    return { ok: true }
  })

  core.register('docs:password-intent-revision', (_params, ctx) => {
    if (
      ctx.transport === 'electron' &&
      (typeof ctx.senderId !== 'number' || options.isDocsRendererTornDown?.(ctx.senderId) === true)
    ) {
      return -1
    }
    return currentDocPasswordIntentRevision()
  })

  core.register('docs:discard-password-intents', (params, ctx) => {
    if (
      ctx.transport === 'electron' &&
      (typeof ctx.senderId !== 'number' || options.isDocsRendererTornDown?.(ctx.senderId) === true)
    ) {
      return { ok: false }
    }
    if (typeof params !== 'number' || !Number.isSafeInteger(params) || params < 0) {
      return { ok: false }
    }
    const key = rendererStateKey(ctx)
    if (key === null) return { ok: false }
    discardDocPasswordIntents(key, params)
    return { ok: true }
  })

  core.register('docs:file-info', async (_params, ctx) => {
    const key = rendererStateKey(ctx)
    if (key === null) return null
    const filePath = renderers.get(key)?.activeDocsPath
    if (!filePath) return null
    const info = await stat(filePath).catch(() => null)
    return info
      ? {
          path: filePath,
          sizeBytes: info.size,
          createdMs: info.birthtimeMs,
          modifiedMs: info.mtimeMs,
        }
      : null
  })

  core.register('docs:pick-image', async (_params, ctx) => {
    if (!ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: options.docsDialogLabels?.().insertImage ?? 'Insert image',
      filters: [
        {
          name: options.docsDialogLabels?.().filterImages ?? 'Images',
          extensions: ['png', 'jpg', 'jpeg', 'gif'],
        },
      ],
      properties: ['openFile'],
    })
    const filePath = selection.filePaths[0]
    if (selection.canceled || !filePath) return null
    const extension = extname(filePath).slice(1).toLowerCase()
    const mime = DOCS_LINK_PICTURE_MIME[extension]
    if (!mime || !['image/png', 'image/jpeg', 'image/gif'].includes(mime)) return null
    return {
      base64: (await readFile(filePath)).toString('base64'),
      mime,
      name: basename(filePath),
      path: filePath,
      url: pathToFileURL(filePath).href,
    }
  })

  core.register(API_METHODS.docsLinkSourceOffer, async (params, ctx) => {
    const rendererKey = rendererStateKey(ctx)
    if (!rendererKey) return
    for (const [token, offer] of docsLinkOffers) {
      if (offer.rendererKey === rendererKey) {
        docsLinkOffers.delete(token)
        docsLinkMarkWaiters.get(token)?.finish(null)
      }
    }
    if (params === null) return
    if (typeof params !== 'string' || params.length === 0 || params.length > 128) return
    const filePath = rendererState(ctx).activeDocsPath
    if (!filePath || !/\.docx$/i.test(filePath)) return
    const info = await stat(filePath).catch(() => null)
    if (!info?.isFile()) return
    docsLinkOffers.set(params, { rendererKey, path: filePath })
  })

  core.register(API_METHODS.docsLinkSourceMarked, (params, ctx) => {
    if (!Array.isArray(params) || typeof params[0] !== 'string') return
    const waiter = docsLinkMarkWaiters.get(params[0])
    if (!waiter || waiter.rendererKey !== rendererStateKey(ctx)) return
    waiter.finish(typeof params[1] === 'string' && params[1] ? params[1] : null)
  })

  core.register(API_METHODS.docsLinkSourceClaim, async (params, ctx) => {
    if (!Array.isArray(params) || typeof params[0] !== 'string' || typeof params[1] !== 'boolean')
      return null
    const [token, commit] = params
    const offer = docsLinkOffers.get(token)
    if (!offer) return null
    const source = renderers.get(offer.rendererKey)
    if (!source || source.activeDocsPath !== offer.path) {
      docsLinkOffers.delete(token)
      return null
    }
    const sourceInfo = await stat(offer.path).catch(() => null)
    if (!sourceInfo?.isFile() || !/\.docx$/i.test(offer.path)) {
      docsLinkOffers.delete(token)
      return null
    }
    if (!commit) return { path: offer.path }
    if (!ctx.broadcast || docsLinkMarkWaiters.has(token) || ctx.signal?.aborted) return null
    return await new Promise<{ path: string; bookmark?: string } | null>((resolveResult) => {
      let settled = false
      const finish = (bookmark: string | null) => {
        if (settled) return
        settled = true
        clearTimeout(timer)
        docsLinkMarkWaiters.delete(token)
        ctx.signal?.removeEventListener('abort', abort)
        const current = renderers.get(offer.rendererKey)
        const valid = docsLinkOffers.get(token) === offer && current?.activeDocsPath === offer.path
        resolveResult(bookmark && valid ? { path: offer.path, bookmark } : null)
      }
      const abort = () => finish(null)
      const timer = setTimeout(() => finish(null), 5000)
      docsLinkMarkWaiters.set(token, { rendererKey: offer.rendererKey, finish })
      ctx.signal?.addEventListener('abort', abort, { once: true })
      try {
        ctx.broadcast?.('docs:link-source-mark', token)
      } catch {
        finish(null)
      }
    })
  })

  core.register('docs:read-link-source', async (params, ctx) => {
    const values = Array.isArray(params) ? params : []
    const source = values[0]
    const kind = values[1]
    if (typeof source !== 'string' || (kind !== 'document' && kind !== 'picture')) {
      return { ok: false, reason: 'unsupported' }
    }
    const filePath = linkSourcePath(source, rendererState(ctx).activeDocsPath)
    if (!filePath) return { ok: false, reason: 'unsupported' }
    try {
      const info = await stat(filePath).catch(() => null)
      if (!info?.isFile()) return { ok: false, reason: 'missing' }
      if (info.size > DOCX_MAX_BYTES) return { ok: false, reason: 'tooLarge' }
      const name = basename(filePath)
      if (kind === 'picture') {
        const extension = extname(filePath).slice(1).toLowerCase()
        const mime = DOCS_LINK_PICTURE_MIME[extension]
        if (!mime) return { ok: false, reason: 'unsupported' }
        return { ok: true, kind, name, base64: (await readFile(filePath)).toString('base64'), mime }
      }
      if (!/\.docx$/i.test(filePath)) return { ok: false, reason: 'unsupported' }
      const bytes = await readFile(filePath)
      if (isEncryptedOoxml(bytes)) return { ok: false, reason: 'password' }
      return {
        ok: true,
        kind,
        name,
        dataUrl:
          ctx.handoffBytes?.(bytes) ??
          'data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,' +
            bytes.toString('base64'),
      }
    } catch {
      return { ok: false, reason: 'failed' }
    }
  })

  core.register('docs:open-link-source', async (params, ctx) => {
    if (typeof params !== 'string') return false
    const filePath = linkSourcePath(params, rendererState(ctx).activeDocsPath)
    if (!filePath) return false
    const info = await stat(filePath).catch(() => null)
    if (!info?.isFile()) return false
    if (options.openLinkSource) return options.openLinkSource(filePath, ctx)
    return (await ctx.openFile?.(filePath)) ?? false
  })

  const moveOpenDocument = async (
    ctx: ApiContext,
    target: (from: string) => string | null,
  ): Promise<{ ok: true; path: string } | { ok: false; error: string }> => {
    const state = rendererState(ctx)
    const from = state.activeDocsPath
    if (!from || !(await stat(from).catch(() => null))) return { ok: false, error: 'missing' }
    const to = target(from)
    if (!to) return { ok: false, error: 'badName' }
    if (to === from) return { ok: true, path: from }
    const existingTarget = await stat(to).catch(() => null)
    if (existingTarget && to.toLowerCase() !== from.toLowerCase()) {
      return { ok: false, error: 'exists' }
    }
    try {
      await moveDocsFile(from, to)
    } catch {
      return { ok: false, error: 'failed' }
    }
    renameDocsOpenedDocument(ctx, from, to)
    options.library.replaceRecentFile(from, to)
    await core.paths.moved(from,to)
    if (options.onDocsFileMoved) options.onDocsFileMoved(ctx, from, to)
    if(!options.onDocsFileMoved || ctx.transport!=='electron')ctx.emit?.('docs:renamed', { oldPath: from, newPath: to })
    return { ok: true, path: to }
  }

  core.register('docs:rename-doc', (params, ctx) =>
    moveOpenDocument(ctx, (from) =>
      typeof params === 'string' ? renamedDocsPath(from, params) : null,
    ),
  )
  core.register('docs:move-doc', async (_params, ctx) => {
    const from = rendererState(ctx).activeDocsPath
    if (!from || !ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: options.docsDialogLabels?.().moveDocument ?? 'Move document',
      defaultPath: dirname(from),
      properties: ['openDirectory', 'createDirectory'],
    })
    const directory = selection.filePaths[0]
    if (selection.canceled || !directory) return null
    return moveOpenDocument(ctx, (path) => join(directory, basename(path)))
  })

  core.register('docs:merge-data-source', async (_params, ctx) => {
    if (!ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: options.docsDialogLabels?.().chooseDataSource ?? 'Choose a data source',
      filters: [
        {
          name: options.docsDialogLabels?.().filterMergeDataSource ?? 'Excel or CSV',
          extensions: [...MERGE_DATA_SOURCE_EXTENSIONS],
        },
      ],
      properties: ['openFile'],
    })
    const filePath = selection.filePaths[0]
    if (selection.canceled || !filePath) return null
    try {
      return { ok: true, source: await readMergeDataSource(filePath) }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('docs:merge-output', async (params, ctx) => {
    const request =
      params !== null && typeof params === 'object' && !Array.isArray(params)
        ? (params as Record<string, unknown>)
        : null
    const rawFiles = Array.isArray(request?.files) ? request.files : []
    if (rawFiles.length === 0) return { ok: false, error: 'nothing to write' }
    if (!['single', 'perRecord', 'labels', 'envelopes'].includes(String(request?.mode))) {
      return { ok: false, error: 'invalid merge mode' }
    }
    const files = rawFiles.map((value) => {
      if (value === null || typeof value !== 'object' || Array.isArray(value)) return null
      const file = value as Record<string, unknown>
      const data = toBytes(file.data)
      return typeof file.name === 'string' && data ? { name: file.name, data } : null
    })
    if (files.some((file) => file === null)) return { ok: false, error: 'invalid merge file' }
    const outputFiles = files as Array<{ name: string; data: Buffer }>
    const write = async (path: string, data: Buffer): Promise<void> => {
      const materialized = await materializeLazyDocx(data)
      await writeFile(path, materialized.bytes)
    }
    try {
      if (request?.mode === 'single' || request?.mode === 'labels') {
        if (!ctx.dialog) return { ok: false, canceled: true }
        const file = outputFiles[0]!
        const selection = await ctx.dialog.showSaveDialog({
          title: options.docsDialogLabels?.().saveAs ?? 'Save merged document',
          defaultPath: mergeOutputFileName(file.name),
          filters: [
            {
              name: options.docsDialogLabels?.().filterWord ?? 'Word documents',
              extensions: ['docx'],
            },
          ],
        })
        if (selection.canceled || !selection.filePath) return { ok: false, canceled: true }
        await write(selection.filePath, file.data)
        return { ok: true, path: selection.filePath, count: 1 }
      }

      if (!ctx.dialog) return { ok: false, canceled: true }
      const selection = await ctx.dialog.showOpenDialog({
        title: options.docsDialogLabels?.().chooseExportFolder ?? 'Choose export folder',
        properties: ['openDirectory', 'createDirectory'],
      })
      const folder = selection.filePaths[0]
      if (selection.canceled || !folder) return { ok: false, canceled: true }
      for (const file of outputFiles) {
        await write(mergeOutputPath(folder, file.name), file.data)
      }
      return { ok: true, folder, count: outputFiles.length }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  const themesDir = join(options.userDataDir, 'Themes')
  const ensureThemesDir = async () => {
    await mkdir(themesDir, { recursive: true })
    return themesDir
  }
  const readThemeXml = async (filePath: string): Promise<string | null> => {
    try {
      if ((await stat(filePath)).size > DOCX_MAX_BYTES) return null
      return await readThemeFileXml(await readFile(filePath))
    } catch {
      return null
    }
  }

  core.register('docs:list-themes', async () => {
    const dir = await ensureThemesDir()
    const names = (await readdir(dir))
      .filter(
        (name) => DOCS_THEME_EXT.test(name) && !name.startsWith('.') && !name.startsWith('~$'),
      )
      .sort((left, right) => left.localeCompare(right))
      .slice(0, DOCS_GALLERY_LIMIT)
    const themes: Array<{ name: string; xml: string }> = []
    for (let offset = 0; offset < names.length; offset += 4) {
      const batch = await Promise.all(
        names.slice(offset, offset + 4).map(async (name) => ({
          name,
          xml: await readThemeXml(join(dir, name)),
        })),
      )
      themes.push(
        ...batch.filter((theme): theme is { name: string; xml: string } => theme.xml !== null),
      )
    }
    return themes
  })

  core.register('docs:save-theme', async (params, ctx) => {
    const values = Array.isArray(params) ? params : []
    const defaultName = values[0]
    const themeXml = values[1]
    if (typeof themeXml !== 'string' || !ctx.dialog) return { ok: false }
    const stem =
      basename(String(defaultName ?? ''))
        .replace(DOCS_THEME_EXT, '')
        .trim() || 'Theme'
    const dir = await ensureThemesDir()
    const selection = await ctx.dialog.showSaveDialog({
      title: options.docsDialogLabels?.().saveAs ?? 'Save theme',
      defaultPath: join(dir, stem + '.thmx'),
      filters: [
        { name: options.docsDialogLabels?.().filterTheme ?? 'Office Theme', extensions: ['thmx'] },
      ],
    })
    if (selection.canceled || !selection.filePath) return { ok: false }
    const filePath = DOCS_THEME_EXT.test(selection.filePath)
      ? selection.filePath
      : selection.filePath + '.thmx'
    try {
      const name = basename(filePath).replace(DOCS_THEME_EXT, '')
      await atomicWriteFile(filePath, Buffer.from(await buildThmx(themeXml, name)))
      return { ok: true, path: filePath }
    } catch (error) {
      return { ok: false, error: String(error), path: filePath }
    }
  })

  core.register('docs:delete-theme', async (params) => {
    if (typeof params !== 'string' || params !== basename(params) || !DOCS_THEME_EXT.test(params)) {
      return false
    }
    try {
      await unlink(join(await ensureThemesDir(), params))
      return true
    } catch {
      return false
    }
  })

  core.register('docs:pick-theme', async (_params, ctx) => {
    if (!ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: options.docsDialogLabels?.().openDocument ?? 'Open theme',
      defaultPath: await ensureThemesDir(),
      filters: [
        { name: options.docsDialogLabels?.().filterTheme ?? 'Office Theme', extensions: ['thmx'] },
        {
          name: options.docsDialogLabels?.().filterWord ?? 'Word documents',
          extensions: ['docx', 'dotx'],
        },
      ],
      properties: ['openFile'],
    })
    const filePath = selection.filePaths[0]
    if (selection.canceled || !filePath) return null
    const name = basename(filePath)
    const known = /\.(thmx|docx|dotx)$/i.test(filePath)
    return { name, xml: known ? await readThemeXml(filePath) : null }
  })

  core.register('docs:list-templates', async () => {
    const dir = join(options.userDataDir, 'Templates')
    await mkdir(dir, { recursive: true })
    const names = (await readdir(dir))
      .filter(
        (name) => DOCS_TEMPLATE_EXT.test(name) && !name.startsWith('.') && !name.startsWith('~$'),
      )
      .sort((left, right) => left.localeCompare(right))
      .slice(0, DOCS_GALLERY_LIMIT)
    const entries: Array<{ name: string; thumbnail?: string }> = []
    for (let offset = 0; offset < names.length; offset += 4) {
      const batch = await Promise.all(
        names.slice(offset, offset + 4).map(async (name) => {
          const filePath = join(dir, name)
          try {
            if (/\.dot$/i.test(name) || (await stat(filePath)).size > DOCX_MAX_BYTES)
              return { name }
            const picture = await templateThumbnail(await readFile(filePath))
            if (!picture || picture.data.length > DOCS_TEMPLATE_THUMBNAIL_LIMIT) return { name }
            return {
              name,
              thumbnail:
                'data:' + picture.mime + ';base64,' + Buffer.from(picture.data).toString('base64'),
            }
          } catch {
            return { name }
          }
        }),
      )
      entries.push(...batch)
    }
    return entries
  })

  const keyOverridesPath = join(options.userDataDir, 'docs-keyboard.json')
  const sanitizeKeyOverrides = (value: unknown): Record<string, string[]> =>
    normalizeKeys(value, process.platform === 'darwin')
  core.register('docs:key-overrides', async () => {
    try {
      const contents = await readFile(keyOverridesPath, 'utf8')
      return sanitizeKeyOverrides(JSON.parse(contents))
    } catch {
      return sanitizeKeyOverrides({})
    }
  })
  core.register('docs:set-key-overrides', async (value, ctx) => {
    const overrides = sanitizeKeyOverrides(value)
    await atomicWriteFile(keyOverridesPath, Buffer.from(JSON.stringify(overrides), 'utf8'))
    options.onDocsKeyOverridesChanged?.(overrides, ctx)
    ctx.broadcast?.('docs:key-overrides-changed', overrides)
    return overrides
  })

  core.register('docs:save', async (params, ctx) => {
    const parsed = decodeSaveParams(params)
    const state = rendererState(ctx)
    if (!parsed) return { ok: false, error: 'invalid save arguments' }
    const [filePath, plainBytes, automatic] = parsed
    const fullPath = resolve(filePath)
    const opened = state.documents.get(fullPath)
    const key = rendererStateKey(ctx)
    if (!opened || key === null)
      return { ok: false, error: 'save target is not an opened document' }
    if (!canWriteDocsPath(ctx, filePath)) {
      return { ok: false, error: 'save target is not an opened document' }
    }
    const currentBytes = await readFile(fullPath).catch(() => null)
    if (!currentBytes || hashBytes(currentBytes) !== opened.hash) {
      if (automatic || !currentBytes || !ctx.dialog) {
        return { ok: false, reason: 'external-modified' }
      }
      const prompt = options.externalChangePrompt?.() ?? {
        message: 'This file was changed outside GenOffice.',
        detail: 'Overwrite the newer file with your document?',
        overwrite: 'Overwrite',
        cancel: 'Cancel',
      }
      const choice = await ctx.dialog.showMessageBox({
        type: 'warning',
        message: prompt.message,
        detail: prompt.detail,
        buttons: [prompt.overwrite, prompt.cancel],
        defaultId: 0,
        cancelId: 1,
      })
      if (choice.response !== 0) return { ok: false, reason: 'external-modified' }
    }
    try {
      const passwordState = snapshotDocPassword(key, fullPath)
      if (opened.encrypted && !passwordState.password && passwordState.intentRevision === null) {
        return { ok: false, error: 'password is required to save this document' }
      }
      const materialized = await materializeLazyDocx(plainBytes)
      const output = passwordState.password
        ? Buffer.from(await encryptOoxml(materialized.bytes, passwordState.password))
        : materialized.bytes
      if (ctx.signal?.aborted || !canWriteDocsPath(ctx, filePath)) {
        return { ok: false, error: 'renderer closed before save' }
      }
      await atomicWriteFile(fullPath, output)
      if (ctx.signal?.aborted || !canWriteDocsPath(ctx, filePath)) {
        return { ok: false, error: 'renderer closed before save' }
      }
      opened.hash = hashBytes(output)
      opened.encrypted = passwordState.password !== null
      opened.password = passwordState.password ?? undefined
      pointLazyMediaAt(
        materialized.hashes,
        fullPath,
        key,
        passwordState.password ? materialized.bytes : undefined,
      )
      const passwordIntentPending = commitDocPasswordSave(key, passwordState, fullPath)
      await invalidateRecoveryCopy(fullPath)
      options.library.recordRecentFile(fullPath)
      return {
        ok: true,
        passwordIntentPending,
        ...(passwordState.password && materialized.hashes.size > 0
          ? { dataUrl: toDataUrl(materialized.bytes, ctx) }
          : {}),
      }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('docs:save-as', async (params, ctx) => {
    const values = Array.isArray(params) ? params : []
    const defaultName = typeof values[0] === 'string' ? values[0] : 'Untitled.docx'
    const bytes = toBytes(values[1])
    const sourcePath = typeof values[2] === 'string' ? resolve(values[2]) : null
    if (!bytes || !ctx.dialog) return { ok: false }
    const suggestedName = basename(defaultName.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_'))
    const saveAsDialog = options.docsSaveAsDialogOptions?.() ?? {
      title: 'Save document as',
      filters: [
        { name: 'Word documents', extensions: ['docx'] },
        { name: 'PDF', extensions: ['pdf'] },
        { name: 'HTML', extensions: ['html', 'htm'] },
        { name: 'Markdown', extensions: ['md'] },
      ],
    }
    const name = suggestedName.toLowerCase().endsWith('.docx') ? suggestedName : suggestedName + '.docx'
    let defaultPath = name
    try {
      defaultPath = join(sourcePath ? dirname(sourcePath) : (core.paths.newFileFolder(ctx) ?? options.defaultSaveDir()), name)
    } catch {
      // A blocked default directory should not prevent choosing another destination.
    }
    const selection = await ctx.dialog.showSaveDialog({
      title: saveAsDialog.title,
      defaultPath,
      filters: saveAsDialog.filters,
    })
    if (ctx.signal?.aborted || selection.canceled || !selection.filePath) return { ok: false }
    const fullPath = resolve(selection.filePath)
    const defaultExportFormats: Record<string, string> = {
      '.pdf': 'pdf',
      '.html': 'html',
      '.htm': 'html',
      '.md': 'markdown',
    }
    const exportAs = options.docsSaveAsExportFormat
      ? options.docsSaveAsExportFormat(fullPath)
      : defaultExportFormats[extname(fullPath).toLowerCase()]
    if (exportAs) {
      const authorized = await options.onDocsExportSelected?.(ctx, fullPath, exportAs)
      if (authorized === false) return { ok: false }
      files.authorizeExportPath(ctx, fullPath)
      return { ok: false, exportAs, path: fullPath }
    }
    if (extname(fullPath).toLowerCase() !== '.docx') {
      return { ok: false, error: 'file name must end with .docx' }
    }
    const state = rendererState(ctx)
    const key = rendererStateKey(ctx)
    if (key === null) return { ok: false }
    const passwordState = snapshotDocPassword(key, sourcePath)
    try {
      await mkdir(dirname(fullPath), { recursive: true })
      const materialized = await materializeLazyDocx(bytes)
      const output = passwordState.password
        ? Buffer.from(await encryptOoxml(materialized.bytes, passwordState.password))
        : materialized.bytes
      if (ctx.signal?.aborted) return { ok: false, error: 'renderer closed before save' }
      await atomicWriteFile(fullPath, output)
      const hash = hashBytes(output)
      const encrypted = passwordState.password !== null
      state.documents.set(fullPath, {
        path: fullPath,
        hash,
        encrypted,
        ...(passwordState.password ? { password: passwordState.password } : {}),
      })
      state.activeDocsPath = fullPath
      state.newDocumentPassword = null
      pointLazyMediaAt(
        materialized.hashes,
        fullPath,
        key,
        passwordState.password ? materialized.bytes : undefined,
      )
      const passwordIntentPending = commitDocPasswordSave(key, passwordState, fullPath)
      options.library.recordRecentFile(fullPath)
      options.onFileOpened?.(fullPath)
      const savedPath = await completeDocsSave(ctx, { path: fullPath, hash, encrypted })
      return {
        ok: true,
        path: savedPath,
        passwordIntentPending,
        ...(passwordState.password && materialized.hashes.size > 0
          ? { dataUrl: toDataUrl(materialized.bytes, ctx) }
          : {}),
      }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('docs:save-new', async (params, ctx) => {
    const parsed = decodeNewSaveParams(params)
    if (!parsed) return { ok: false, error: 'invalid save arguments' }
    const [defaultName, plainBytes] = parsed
    const name = basename(defaultName.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_'))
    if (!name || extname(name).toLowerCase() !== '.docx') {
      return { ok: false, error: 'file name must end with .docx' }
    }
    const state = rendererState(ctx)
    const key = rendererStateKey(ctx)
    if (key === null) return { ok: false }
    const passwordState = snapshotDocPassword(key, null)
    const fileName = extname(name).toLowerCase() === '.docx' ? name : name + '.docx'
    const dir = core.paths.newFileFolder(ctx) ?? options.defaultSaveDir()
    const filePath = options.uniquePath(dir, fileName)
    try {
      const materialized = await materializeLazyDocx(plainBytes)
      const output = passwordState.password
        ? Buffer.from(await encryptOoxml(materialized.bytes, passwordState.password))
        : materialized.bytes
      if (ctx.signal?.aborted) return { ok: false, error: 'renderer closed before save' }
      await mkdir(dirname(filePath), { recursive: true })
      await atomicWriteFile(filePath, output)
      if (ctx.signal?.aborted) {
        await unlink(filePath).catch(() => {})
        return { ok: false, error: 'renderer closed before save' }
      }
      const hash = hashBytes(output)
      const encrypted = passwordState.password !== null
      state.documents.set(filePath, {
        path: filePath,
        hash,
        encrypted,
        ...(passwordState.password ? { password: passwordState.password } : {}),
      })
      state.activeDocsPath = filePath
      state.newDocumentPassword = null
      pointLazyMediaAt(
        materialized.hashes,
        filePath,
        key,
        passwordState.password ? materialized.bytes : undefined,
      )
      const passwordIntentPending = commitDocPasswordSave(key, passwordState, filePath)
      options.library.recordRecentFile(filePath)
      options.onFileOpened?.(filePath)
      const savedPath = await completeDocsSave(ctx, { path: filePath, hash, encrypted })
      return {
        ok: true,
        path: savedPath,
        passwordIntentPending,
        ...(passwordState.password && materialized.hashes.size > 0
          ? { dataUrl: toDataUrl(materialized.bytes, ctx) }
          : {}),
      }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('docs:save-to', async (params, ctx) => {
    const values = Array.isArray(params) ? params : []
    const filePath = values[0]
    const bytes = toBytes(values[1])
    const overwrite = values[2] === true
    if (typeof filePath !== 'string' || !isAbsolute(filePath)) {
      return { ok: false, error: 'path must be absolute' }
    }
    if (extname(filePath).toLowerCase() !== '.docx') {
      return { ok: false, error: 'path must point to a .docx file' }
    }
    if (!bytes) return { ok: false, error: 'invalid document data' }
    const isAuthorized = () => options.canDocsSaveToPath?.(ctx, filePath) === true
    if (!isAuthorized()) return { ok: false, error: 'save target was not authorized' }
    const existing = await stat(filePath).catch(() => null)
    const existed = existing?.isFile() === true
    if (existing && !existed) return { ok: false, error: 'save target is not a file' }
    if (!overwrite && existed) {
      return {
        ok: false,
        error: 'file already exists: ' + filePath + ' (pass overwrite:true to replace it)',
      }
    }

    const key = rendererStateKey(ctx)
    if (key === null) return { ok: false, error: 'renderer identity is unavailable' }
    const passwordState = snapshotDocPassword(key, null)
    try {
      await mkdir(dirname(filePath), { recursive: true })
      const materialized = await materializeLazyDocx(bytes)
      const output = passwordState.password
        ? Buffer.from(await encryptOoxml(materialized.bytes, passwordState.password))
        : materialized.bytes
      if (ctx.signal?.aborted || !isAuthorized()) return { ok: false }
      await atomicWriteFile(filePath, output)
      const rollback = async (): Promise<{ ok: false }> => {
        if (!existed) await unlink(filePath).catch(() => {})
        return { ok: false }
      }
      if (ctx.signal?.aborted || !isAuthorized()) return rollback()

      const hash = hashBytes(output)
      const encrypted = passwordState.password !== null
      const state = rendererState(ctx)
      state.documents.set(resolve(filePath), {
        path: resolve(filePath),
        hash,
        encrypted,
        ...(passwordState.password ? { password: passwordState.password } : {}),
      })
      state.activeDocsPath = resolve(filePath)
      pointLazyMediaAt(
        materialized.hashes,
        filePath,
        key,
        passwordState.password ? materialized.bytes : undefined,
      )
      const passwordIntentPending = commitDocPasswordSave(key, passwordState, filePath)
      options.library.recordRecentFile(filePath)
      const savedPath = await completeDocsSave(ctx, { path: filePath, hash, encrypted })
      return {
        ok: true,
        path: savedPath,
        passwordIntentPending,
        ...(passwordState.password && materialized.hashes.size > 0
          ? { dataUrl: toDataUrl(materialized.bytes, ctx) }
          : {}),
      }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('docs:write-recovery', async (params, ctx) => {
    const values = Array.isArray(params) ? params : []
    const rawFilePath = typeof values[0] === 'string' ? values[0] : ''
    const filePath = rawFilePath ? resolve(rawFilePath) : ''
    const bytes = toBytes(values[1])
    const state = rendererState(ctx)
    const key = rendererStateKey(ctx)
    const opened = state.documents.get(filePath)
    if (!opened || !bytes || key === null) return { ok: false }
    if (!canWriteDocsPath(ctx, rawFilePath)) return { ok: false }
    try {
      const epoch = recoveryEpochs.get(filePath) ?? 0
      const output = prepareRecoveryDocx(key, filePath, bytes)
      if (!output) return { ok: false }
      const target = recoveryPath(options.userDataDir, filePath)
      await mkdir(dirname(target), { recursive: true })
      if (ctx.signal?.aborted || !canWriteDocsPath(ctx, rawFilePath)) return { ok: false }
      await atomicWriteFile(target, output)
      if (
        ctx.signal?.aborted ||
        !canWriteDocsPath(ctx, rawFilePath) ||
        epoch !== (recoveryEpochs.get(filePath) ?? 0)
      ) {
        await unlink(target).catch(() => {})
        return { ok: false }
      }
      return { ok: true }
    } catch {
      return { ok: false }
    }
  })

  core.register('win:detached-count', (_params, ctx) =>
    ctx.transport === 'electron' ? (options.detachedWindowCount?.() ?? 0) : 0,
  )
  registerZoteroCommandService(core)
  core.register('zotero:available', () => zoteroAvailable())
  core.register('zotero:local-search', (params) =>
    searchZoteroItems(typeof params === 'string' ? params : ''),
  )
  core.register('zotero:local-collections', () => listZoteroCollections())
  core.register('zotero:local-collection-items', (params) => {
    const values = Array.isArray(params) ? params : []
    return listZoteroCollectionItems(
      typeof values[0] === 'string' ? values[0] : null,
      typeof values[1] === 'string' ? values[1] : '',
      typeof values[2] === 'number' && Number.isInteger(values[2]) && values[2] >= 0
        ? values[2]
        : 0,
    )
  })
  core.register('zotero:local-cite-data', (params) => {
    const values = Array.isArray(params) ? params : []
    return zoteroCiteData(
      Array.isArray(values[0])
        ? values[0].filter((key): key is string => typeof key === 'string')
        : [],
      typeof values[1] === 'string' ? values[1] : 'apa',
    )
  })

  return {
    openDocsDocument,
    discardRecovery: async (context, filePath) => {
      const state = renderers.get(rendererStateKey(context) ?? '')
      const fullPath = resolve(filePath)
      if (state?.documents.has(fullPath)) await invalidateRecoveryCopy(fullPath)
    },
    adoptDocsOpenedDocument,
    closeRenderer,
    renameDocsOpenedDocument,
  }
}
