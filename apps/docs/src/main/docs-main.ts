import {registerProjectService} from '@genoffice/backend-core/project-service'
import {registerEditorRecentService} from '@genoffice/backend-core/editor-recent-service'
import {attachElectronBackend} from '@genoffice/backend-adapter-electron'
import { electronHtmlDocxHost } from '@genoffice/backend-adapter-electron/html-docx'
import {BackendCore} from '@genoffice/backend-core/core'
import {registerDocsServices} from '@genoffice/backend-core/docs-services'
import type {EditorRuntimeServicesOptions} from '@genoffice/backend-core/editor-runtime-services'
import type {ApiContext} from '@genoffice/api-contract'
import {OPENABLE_EXTENSIONS} from '@genoffice/electron-utils/openable-files'
import { attachElectronAiProvider } from '@genoffice/backend-adapter-electron/ai-provider'
import { createHash, randomUUID } from 'node:crypto'
import { handOffBytes } from './byte-handoff'
import { existsSync, readFileSync, renameSync, statSync, unlinkSync } from 'node:fs'
import { readFile, stat } from 'node:fs/promises'
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path'
import {
  BrowserWindow,
  Menu,
  WebContentsView,
  app,
  clipboard,
  dialog,
  ipcMain,
  nativeImage,
  net,
  screen,
  session,
  shell,
  webContents,
} from 'electron'
import {
  isHiddenExportPath,
  appMenuLabels,
  appMenuTemplate,
  configuredDefaultSaveDir,
  configuredAuthorName,
  contextMenuLabels,
  fetchRemoteImage,
  installContextMenu,
  setContextMenuInterceptor,
  installNavigationGuard,
  isHeadlessMode,
  printHtmlToPdf,
  safeExternalUrl,
  saveAsSuggestion,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  aboutMenuItem,
  checkUpdatesMenuItem,
  toggleDevToolsItem,
  hasSettingsInvoker,
  settingsMenuItem,
  type HeadlessExportFormat,
  type HeadlessExportTarget,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
  MAX_REMOTE_IMAGE_BYTES,
  readBodyCapped,
  writeJsonAtomic,
  isBesideDocument,
  sharedPathGrants,
  recoveryCopyDiskNewer,

  tileWindows,
} from '@genoffice/electron-utils'
import {
  configureMetricsCache,
  familyAliases,
  familyVerticalMetrics,
} from '@genoffice/font-metrics'
import { getUiLang, normalizeLang, setUiLang } from '@genoffice/i18n'
import type {
  IpcMainInvokeEvent,
  MenuItem,
  MenuItemConstructorOptions,
  OpenDialogOptions,
  SaveDialogOptions,
  WebContents,
} from 'electron'
import { prepareDocumentForOpen as prepareDocument, confirmDocumentImport } from '@genoffice/backend-core/docs-import'
import { setAiUserAgent, setRescueFetch } from '@genoffice/ai-provider'

import { generateImageTool, analyzeMediaTool, documentMediaRoots } from '@genoffice/ai-search'
import type {
  AiDocContent,
  DocFileInfo,
  DocMoveResult,
  ContextMenuRequest,
  CreateDocumentRequest,
  CreateDocumentResult,
  DecryptOpenResult,
  DocsTabInfo,
  MenuCommand,
  MergeOutputRequest,
  OpenDocxResult,
  OrganizerFileResult,
  LinkPictureMime,
  PickDocxResult,
  PickLinkFileResult,
  SpellLanguages,
  PickThemeResult,
  SavedThemeEntry,
  SaveThemeResult,
  TemplateEntry,
  TemplatePreviewRect,
} from '../shared/ipc'
import {
  MARKDOWN_MEDIA_DIR_TOKEN,
  MAX_COPY_IMAGE_META_CHARS,
  type MarkdownImage,
} from '../shared/ipc'
import { copyImageDisplaySize, validCopyImageDataUrl } from './copy-image-guard'
import {
  COMMANDS,
  toCommandMenuState,
  type CommandDef,
  type CommandId,
  type CommandMenuState,
} from '../shared/commands'
import { tDocsHost as tMain } from '../shared/host-strings'
import { DOCS_MENU, type MenuNode, type MenuSlot, type MenuTop } from '../shared/menu-layout'
import {
  bindingId,
  keepsAccelerator,
  menuAccelerator,
  sanitizeKeyOverrides,
  type KeyOverrides,
} from '../shared/keybindings'
import { MERGE_DATA_SOURCE_EXTENSIONS, readMergeDataSource } from './merge-data-source'
import { mergeOutputFileName, mergeOutputPath } from './merge-output'
import { ClickClaims } from '../shared/context-menu-claims'
import { SAVE_AS_EXPORT_FILTERS, saveAsExportFormat } from '../shared/save-as-format'
import {
  OPENABLE_DOC_EXTENSIONS,
  docImportKindForPath,
  findOpenableDocPath,
  isOpenableDocPath,
} from '../shared/open-file'
import { atomicWriteFile, looksLikeZip } from './atomic-write'
import {
  buildThmx,
  readThemeFileXml,
  templateThumbnail,
  withTemplateThumbnail,
} from '@genoffice/docx-engine'
import { uniquePathIn } from './file-name'
import { mapBounded } from './map-bounded'
// the shell imports it from here
export { uniquePathIn }
import {
  adoptLazyMediaHashes,
  forgetLazyMediaOwner,
  materializeLazyDocx,
  moveLazyMediaSource,
  openLazyDocx,
  pointLazyMediaAt,
  readLazyMedia,
  registerLazyMediaProtocol,
} from './lazy-media'
import { inlineLazyMediaInHtml } from './lazy-media-inline'
import {
  commitDocPasswordSave,
  currentDocPasswordIntentRevision,
  decryptDocx,
  decryptRecoveryCopy,
  discardDocPasswordIntents,
  DocxDecryptError,
  docPasswordFor,
  encryptDocx,
  forgetDocPasswords,
  isEncryptedDocx,
  markDiskEncrypted,
  prepareRecoveryDocx,
  rememberDocPassword,
  renameDocPassword,
  setDocPassword,
  snapshotDocPassword,
} from './docx-encryption'
import { ipcBytes } from './ipc-bytes'
import { isExternallyModified, type DiskFileState } from './external-change'
import {
  printJobOptions,
  printPaperOption,
  printScaleOption,
  validPrintGeometry,
  validPrintPaper,
} from './print-args'
import { printPdfViaCups } from '@genoffice/electron-utils/print-cups'
import { printOutcome } from '@genoffice/electron-utils/print-job'
import { addPdfInternalLinks } from './pdf-links'
import { createLibraryStore, type LibraryStore } from '@genoffice/backend-core/library'
import {
  createGeneratedDocument,
  sanitizeGeneratedDocumentName,
} from '@genoffice/backend-core/document-creation'
import { archiveOriginalDocument } from '@genoffice/backend-core/docx-originals'
import { initDocsAutoUpdater } from './updater'

/**
 * Docs main-process logic as an embeddable module: no top-level side effects.
 * Standalone mode (apps/docs entry) calls startDocsStandalone(); the unified
 * shell (apps/shell) instead calls configureDocsRuntime() + registerDocsIpc()
 * + createDocsWindow() and owns the app lifecycle itself.
 */

const isDev = !!process.env.ELECTRON_RENDERER_URL

type MainKey = Parameters<typeof tMain>[1]
// a command's menuKey must be a real entry of the menu dictionary
void (COMMANDS satisfies Record<string, { menuKey?: MainKey; planned?: true }>)
const tm = (key: MainKey, params?: Parameters<typeof tMain>[2]) => tMain(getUiLang(), key, params)

export function docsRecoveryPrompt(diskNewer: boolean) {
  return {
    title: tm('autosaveFoundTitle'),
    message: tm('autosaveFoundBody'),
    detail: diskNewer ? tm('autosaveDiskNewer') : '',
    restore: tm('autosaveRestore'),
    discard: tm('autosaveDiscard'),
  }
}

export function docsSaveAsDialogOptions() {
  return {
    title: tm('dlgSaveAs'),
    filters: [{ name: tm('filterWord'), extensions: ['docx'] }, ...SAVE_AS_EXPORT_FILTERS],
  }
}

export function docsSaveAsExportFormat(filePath: string): string | null {
  return saveAsExportFormat(filePath)
}

export function docsExternalChangePrompt(): {
  message: string
  detail: string
  overwrite: string
  cancel: string
} {
  return {
    message: tm('extModifiedMsg'),
    detail: tm('extModifiedDetail'),
    overwrite: tm('btnOverwrite'),
    cancel: tm('btnCancel'),
  }
}

export function aiProviderMessages() {
  return {
    gskNotLoggedIn: () => tm('errGskNotLoggedIn'),
    noApiKey: (provider: string) => tm('errNoApiKey', { provider }),
    noModel: () => tm('errNoModel'),
    busy: () => tm('errAiBusy'),
    region: () => tm('errAiRegion'),
  }
}

// ---- runtime configuration (paths differ when bundled into the shell) ----

interface DocsRuntimeConfig {
  /** absolute path to the docs preload bundle */
  preloadPath: string
  /** dev-server URL for the docs renderer (wins over rendererFile) */
  rendererUrl?: string | undefined
  /** absolute path to the built docs renderer index.html */
  rendererFile: string
}

let runtime: DocsRuntimeConfig = {
  preloadPath: join(__dirname, '../preload/index.js'),
  rendererUrl: process.env.ELECTRON_RENDERER_URL,
  rendererFile: join(__dirname, '../renderer/index.html'),
}

export function configureDocsRuntime(config: DocsRuntimeConfig): void {
  runtime = config
  // shell mode: the shell queues argv files itself (per-tab pendingWindowOpens);
  // the module-scope fallback would leak the double-clicked file into the next
  // blank tab's consume-pending-open
  pendingOpenPath = null
}

let mainWindow: BrowserWindow | null = null
let rendererReady = false
let pendingOpenPath = findOpenableDocPath(process.argv)
/** documents queued for windows/tabs spawned via New Tab, keyed by webContents id */
const pendingWindowOpens = new Map<number, string>()
/** what a link in a document may hand to the system: web pages and the mail program */
const LINK_PROTOCOLS = ['http:', 'https:', 'mailto:']
/** webContents ids that should open as a new blank doc instead of the start screen */
const pendingNewBlankIds = new Set<number>()

/** mark a docs webContents as "open blank on first consume" (called by the shell for home:new-doc) */
export function markDocsNewBlank(wcId: number): void {
  pendingNewBlankIds.add(wcId)
}

export function consumeDocsNewBlank(wcId: number): boolean {
  rendererReady = true
  const pending = pendingNewBlankIds.has(wcId)
  pendingNewBlankIds.delete(wcId)
  return pending
}

/** web-server mode: a browser tab connects with ?path= and seeds its pending
 *  open the way createDocsView does for a desktop view; the per-id destroyed
 *  cleanup createDocsView also registers is covered by the bridge's tab object */
export function queueDocsPendingOpen(wcId: number, path: string): void {
  pendingWindowOpens.set(wcId, path)
}

/** AI-authored content waiting for its create_document tab, keyed by webContents id */
const pendingAiDocContents = new Map<number, AiDocContent>()

/** queue AI content for a fresh blank docs tab (called by the shell right after creating the view) */
export function queueDocsAiContent(wcId: number, content: AiDocContent): void {
  pendingAiDocContents.set(wcId, content)
}

export function consumeDocsAiContent(wcId: number): AiDocContent | null {
  const content = pendingAiDocContents.get(wcId) ?? null
  pendingAiDocContents.delete(wcId)
  return content
}

/** a document made in another tab (a comparison result) waiting for the tab that shows it */
export interface ResultDoc {
  bytes: Buffer
}
const pendingResultDocs = new Map<number, ResultDoc>()

/** queue a made document for a fresh docs tab, which opens it untitled (called by the shell right after creating the view) */
export function queueDocsResultDoc(wcId: number, doc: ResultDoc): void {
  pendingResultDocs.set(wcId, doc)
}

/** the single real BrowserWindow hosting the tab strip, used as dialog parent in tab mode */
let docsShellWindow: BrowserWindow | null = null
export function setDocsShellWindow(win: BrowserWindow | null): void {
  docsShellWindow = win
}

/** the window hosting a tab's WebContentsView when BrowserWindow.fromWebContents
 *  cannot tell (detached "Open in New Window" editors) */
let hostWindowHook: ((wc: WebContents) => BrowserWindow | undefined) | null = null
export function setDocsHostWindowHook(
  fn: ((wc: WebContents) => BrowserWindow | undefined) | null,
): void {
  hostWindowHook = fn
}

function hostWindowFor(wc: WebContents | null | undefined): BrowserWindow | undefined {
  const own = wc && (hostWindowHook?.(wc) ?? BrowserWindow.fromWebContents(wc))
  if (own && !own.isDestroyed()) return own
  return docsShellWindow && !docsShellWindow.isDestroyed() ? docsShellWindow : undefined
}

/** injected by the shell in tab mode: resolves the webContents of the currently active docs tab,
 * used for menu-command forwarding where there is no IpcMainInvokeEvent to key off of. */
let activeDocsResolver: (() => WebContents | null) | null = null
export function setActiveDocsResolver(fn: (() => WebContents | null) | null): void {
  activeDocsResolver = fn
}

function activeDocsWebContents(): WebContents | null {
  if (activeDocsResolver) return activeDocsResolver()
  return BrowserWindow.getFocusedWindow()?.webContents ?? mainWindow?.webContents ?? null
}

/** default folder where new files land on their first (silent) save; shared with the other editors via shell. User-configurable (app-settings.json), falls back to <Documents>/GenOffice. */
export function defaultSaveDir(): string {
  return configuredDefaultSaveDir(app)
}

/**
 * An encrypted file the window holds no password for does not become a
 * document yet: core hands back a password marker with no side effects and
 * the renderer runs the replace guard once the password decrypted it
 * (submitDocPwd). Guarding here as well would prompt twice, and a Don't Save
 * answer would drop the recovery copy before anything replaced the document.
 */
async function opensAsPasswordPrompt(filePath: string): Promise<boolean> {
  try {
    return isEncryptedDocx(await readFile(filePath))
  } catch {
    return false
  }
}

export function openExternalDocx(filePath: string | null): void {
  if (!filePath) return
  // .odt/.ott and legacy Word .doc/.dot join the flow as an import (converted
  // .docx copy), like the shell route
  if (!isOpenableDocPath(filePath)) return
  const win = BrowserWindow.getFocusedWindow() ?? mainWindow
  if (!rendererReady || !win) {
    pendingOpenPath = filePath
    return
  }
  void (async () => {
    const wcId = win.webContents.id
    const prepared = await prepareDocumentForOpen(filePath, win)
    if (!prepared) return null
    if (
      rendererReady &&
      !(await opensAsPasswordPrompt(prepared)) &&
      !(await requestDocsClose(win.webContents, win))
    ) {
      return
    }
    return docsBackendSessionHooks?.openDocument(wcId,prepared)
  })()
    .then((result) => {
      if (!result || win.isDestroyed()) return
      if (win.isMinimized()) win.restore()
      win.show()
      win.focus()
      win.webContents.send('docs:opened', result)
    })
    .catch((err) => dialog.showErrorBox(tm('dlgOpenDoc'), String(err)))
}

function userDataPath(...parts: string[]): string {
  return join(app.getPath('userData'), ...parts)
}

function readJson<T>(path: string, fallback: T): T {
  try {
    if (existsSync(path)) return JSON.parse(readFileSync(path, 'utf-8')) as T
  } catch {
    /* corrupted state file: fall back to defaults */
  }
  return fallback
}

// ---- recent / starred library (backend-core owns persistence) ----

const APP_SETTINGS_PATH = () => join(app.getPath('userData'), 'app-settings.json')

let libraryStore: LibraryStore | null = null
const getLibrary = (): LibraryStore => {
  libraryStore ??= createLibraryStore(
    {
      recentPath: userDataPath('recent.json'),
      starredPath: userDataPath('starred.json'),
      settingsPath: APP_SETTINGS_PATH(),
    },
    { onChanged: () => buildDocsMenu() },
  )
  return libraryStore
}

export function readRecentFiles(): string[] {
  return getLibrary().readRecentFiles()
}

export function recordRecentFile(filePath: string): void {
  try {
    getLibrary().recordRecentFile(filePath)
  } catch (err) {
    // the document itself is already saved; a lost recents entry must not fail the save
    console.warn('[docs] recent.json write failed:', err)
  }
}

function pushRecent(filePath: string): void {
  recordRecentFile(filePath)
}

export function removeRecentFiles(filePaths: string[]): void {
  getLibrary().removeRecentFiles(filePaths)
}

/** shell notification: the file of an open view was renamed on disk (renamed in
 *  the Home list) — push to the matching renderer so it syncs its save path and
 *  title bar (docs keeps path state on the renderer side). */
export function docsFileRenamed(wc: WebContents, oldPath: string, newPath: string): void {
  // keep the save allowlist in sync so docs:save accepts the renamed path
  docWritablePaths.get(wc.id)?.delete(oldPath)
  allowDocWrite(wc.id, newPath)
  rememberOpenDoc(wc.id, newPath)
  // an encrypted document's password must follow the path, or the next save
  // finds no password under the new name and silently writes plaintext
  docsBackendSessionHooks?.renameOpenedDocument(wc.id,oldPath,newPath)
  wc.send('docs:renamed', { oldPath, newPath })
}

export function replaceRecentFile(oldPath: string, newPath: string): void {
  getLibrary().replaceRecentFile(oldPath, newPath)
}

export function readStarredFiles(): string[] {
  return getLibrary().readStarredFiles()
}

export function toggleStarredFile(filePath: string): void {
  getLibrary().toggleStarredFile(filePath)
}

export function addStarredFiles(filePaths: string[]): number {
  return getLibrary().addStarredFiles(filePaths)
}

export function removeStarredFiles(filePaths: string[]): void {
  getLibrary().removeStarredFiles(filePaths)
}

export function setStarredGroup(filePaths: string[], group: string | null): void {
  getLibrary().setStarredGroup(filePaths, group)
}

export function readStarredGroups(): string[] {
  return getLibrary().readStarredGroups()
}

export function readStarredGroupMap(): Map<string, string> {
  return getLibrary().readStarredGroupMap()
}

/** per-renderer paths writable via docs:save — populated by open/save-as flows */
const docWritablePaths = new Map<number, Set<string>>()
/** per-renderer PDF export targets authorized via the export save dialog */
const pdfWritablePaths = new Map<number, Set<string>>()
const tornDownWcIds = new Set<number>()

// per renderer, kept current on open/save/save-as/rename; only the local-media allowlist reads it
const openDocByWc = new Map<number, string>()

/** Attachment reads verify against what this view's user put in front of the
 *  app: dialog picks, OS drops and clipboard file pastes land in the shared
 *  grant ledger (shell records them), and files sitting beside the open
 *  document are its own neighbors. Everything else is refused — without this
 *  the extension whitelist was the only bar between a compromised renderer
 *  and arbitrary file reads. */
function canReadAttachment(wcId: number, filePath: string): boolean {
  return sharedPathGrants().has(wcId, filePath) || isBesideDocument(openDocByWc.get(wcId), filePath)
}

export function canDocsAttachmentPath(wcId: number, filePath: string): boolean {
  return canReadAttachment(wcId, filePath)
}

export function docsAttachmentMessages() {
  return {
    dialogTitle: tm('dlgAddAttachment'),
    supportedFiles: tm('filterSupported'),
    allFiles: tm('filterAll'),
    unsupportedExtension: (ext: string) => tm('errUnsupportedExt', { ext }),
    notFile: tm('errNotFile'),
    tooLarge: (mb: number) => tm('errTooLarge', { mb }),
    imageTooLarge: tm('errImageTooLarge'),
    unreadable: tm('errUnreadable'),
    fileTooLarge: tm('errFileTooLarge'),
    parseFailed: tm('errParseFailed'),
    imageNoText: tm('errImageNoText'),
    notImage: tm('errNotImage'),
  }
}

function rememberOpenDoc(wcId: number, filePath: string): void {
  openDocByWc.set(wcId, filePath)
}

function allowDocWrite(wcId: number, filePath: string): void {
  const set = docWritablePaths.get(wcId) ?? new Set<string>()
  set.add(filePath)
  docWritablePaths.set(wcId, set)
}

/** MCP save_session: the shell resolved this path for the tab, so docs:save-to may write it */
export function authorizeMcpDocWrite(wcId: number, filePath: string): void {
  allowDocWrite(wcId, filePath)
}


function canDocWrite(wcId: number, filePath: string): boolean {
  return docWritablePaths.get(wcId)?.has(filePath) === true
}

export function canDocsWritePath(wcId: number, filePath: string): boolean {
  return !tornDownWcIds.has(wcId) && canDocWrite(wcId, filePath)
}

export function isDocsRendererTornDown(wcId: number): boolean {
  return tornDownWcIds.has(wcId)
}

function allowPdfWrite(wcId: number, filePath: string): void {
  const set = pdfWritablePaths.get(wcId) ?? new Set<string>()
  set.add(filePath)
  pdfWritablePaths.set(wcId, set)
}

// Fidelity-harness escape hatch: headless runs have no save dialog to authorize
// paths, so an explicitly configured directory (set only by our test scripts)
// is treated as pre-authorized for PDF export.
const testExportDir = process.env.GENOFFICE_TEST_EXPORT_DIR || null

function canPdfWrite(wcId: number, filePath: string): boolean {
  if (testExportDir && filePath.startsWith(testExportDir + '/')) return true
  return pdfWritablePaths.get(wcId)?.has(filePath) === true
}

// Word's Ignore All lasts for the document session. Chromium has no
// per-document skip list, so the word sits in the custom dictionary while a
// renderer holds it and leaves when the last holder goes; the journal pulls
// crash-orphaned words back out on the next start.
const SPELL_IGNORED_PATH = () => userDataPath('spell-ignored.json')
function dropDocWriter(wcId: number,discardRecovery=false): void {
  docsBackendSessionHooks?.closeRenderer(wcId,discardRecovery)
  docWritablePaths.delete(wcId)
  pdfWritablePaths.delete(wcId)
  openDocByWc.delete(wcId)
  // Destroyed renderers count as torn down too: window-close paths never run
  // teardownDocsRenderer, but an in-flight save handler resuming after the
  // destruction must still fail its re-check (wcIds are never reused, so the
  // set only accumulates a few integers per session).
  tornDownWcIds.add(wcId)
}

/** A closed docs tab detaches without destroying its webContents (shell freeze
 * workaround), so the orphan must lose write access and stop its timers — otherwise
 * its 30s recovery loop resurrects content the user already discarded. */
export function teardownDocsRenderer(contents: WebContents): void {
  dropDocWriter(contents.id,!contents.isDestroyed()&&!contents.isCrashed())
  if (!contents.isDestroyed()) contents.send('docs:teardown')
}

const THUMBNAIL_WIDTH_PX = 320

/** What the window shows at `rect`, as a small JPEG; null when there is nothing to take. */
async function capturePreview(
  sender: WebContents,
  rect: TemplatePreviewRect | undefined,
): Promise<Uint8Array | null> {
  const sides = rect ? [rect.x, rect.y, rect.width, rect.height].map(Math.round) : []
  if (sides.length !== 4 || sides.some((v) => !Number.isFinite(v) || v < 0)) return null
  const [x, y, width, height] = sides
  if (width < 16 || height < 16) return null
  try {
    const image = await sender.capturePage({ x, y, width, height })
    if (image.isEmpty()) return null
    return image.resize({ width: THUMBNAIL_WIDTH_PX, quality: 'best' }).toJPEG(82)
  } catch {
    return null
  }
}

/** The renderer's own picture of the first page, when it is a JPEG of thumbnail size. */
function printedThumbnail(data: unknown): Uint8Array | null {
  const bytes = ipcBytes(data)
  if (!bytes || bytes.byteLength === 0 || bytes.byteLength > 1024 * 1024) return null
  const image = nativeImage.createFromBuffer(bytes)
  if (image.isEmpty() || image.getSize().width > THUMBNAIL_WIDTH_PX * 2) return null
  return image.toJPEG(82)
}

export async function captureDocsTemplateThumbnail(
  wcId: number,
  preview: unknown,
  printed: unknown,
): Promise<Uint8Array | null> {
  const contents = webContents.fromId(wcId)
  const captured =
    contents && !contents.isDestroyed()
      ? await capturePreview(contents, preview as TemplatePreviewRect | undefined)
      : null
  return captured ?? printedThumbnail(printed)
}

export async function confirmDocsLegacyTemplate(wcId: number, path: string): Promise<boolean> {
  const contents = webContents.fromId(wcId)
  const parent = contents ? (BrowserWindow.fromWebContents(contents) ?? undefined) : undefined
  return confirmLossyImport(path, 'word97', parent)
}

export { canPdfWrite as canDocsExportPath, openGeneratedFile as openDocsExportedFile }

/** the windows showing a Docs document: inside the suite the other apps' windows are not among them */
const docsWindows = (): BrowserWindow[] =>
  (shellHooks?.docsWindows?.() ?? BrowserWindow.getAllWindows()).filter(
    (w) => !w.isDestroyed() && w.isVisible(),
  )

/** Window > Zoom All: every Docs window to its zoomed size, or all back when they already are */
function zoomAllWindows(): void {
  const windows = docsWindows().filter((w) => !w.isMinimized() && w.isMaximizable())
  const grow = windows.some((w) => !w.isMaximized())
  for (const w of windows) {
    if (grow) w.maximize()
    else w.unmaximize()
  }
}

export function docsFileDialogs(parent?: BrowserWindow): import('@genoffice/api-contract').ApiDialogContext {
  return {
    showOpenDialog: (options) => showOpenDialogWithMemory(dialog,parent,options as OpenDialogOptions),
    showSaveDialog: (options) => showSaveDialogWithMemory(dialog,parent,options as SaveDialogOptions,defaultSaveDir),
    showMessageBox: (options) => parent && !parent.isDestroyed()
      ? dialog.showMessageBox(parent, options as Electron.MessageBoxOptions)
      : dialog.showMessageBox(options as Electron.MessageBoxOptions),
  }
}

function prepareDocumentForOpen(filePath: string, parent?:BrowserWindow) {
  return prepareDocument(filePath, app.getPath('userData'), {transport:'electron',dialog:docsFileDialogs(parent)})
}

export function canOpenDocsPath(wcId:number,filePath:string):boolean {
  return process.env.GENOFFICE_E2E === '1' || readRecentFiles().includes(filePath) || sharedPathGrants().has(wcId,filePath)
}

export function consumeDocsPendingOpen(wcId:number): string | ResultDoc | null {
  rendererReady = true
  const made = pendingResultDocs.get(wcId)
  if (made) {pendingResultDocs.delete(wcId); return made}
  const queued = pendingWindowOpens.get(wcId)
  if (queued) {pendingWindowOpens.delete(wcId); return queued}
  const path = pendingOpenPath
  pendingOpenPath=null
  return path
}

function confirmLossyImport(filePath:string, kind: NonNullable<ReturnType<typeof docImportKindForPath>>,parent?:BrowserWindow) {
  return confirmDocumentImport(filePath,kind,app.getPath('userData'),{transport:'electron',dialog:docsFileDialogs(parent)})
}

// ---- print / export PDF ----

const TWIPS_PER_INCH = 1440

// ---- AI settings + chat proxy (main process avoids renderer CORS) ----
// provider metadata, settings defaults/migration, and per-provider streaming/chat
// implementations live in @genoffice/ai-provider, shared with apps/sheets.

const SETTINGS_PATH = () => userDataPath('ai-settings.json')

/**
 * AI settings + chat/stream proxy handlers. Split out so the shell can
 * register them exactly once for all window types (docs, sheets, home) —
 * sheets' standalone AI handlers use the same channel names.
 */
let backendOwnedDocsChannels: ReadonlySet<string> = new Set()

export function setDocsBackendOwnedChannels(channels: readonly string[]): void {
  backendOwnedDocsChannels = new Set(channels)
}

function registerDocsIpcHandler(
  channel: string,
  listener: Parameters<typeof ipcMain.handle>[1],
): void {
  if (backendOwnedDocsChannels.has(channel)) return
  ipcMain.handle(channel, listener)
}


export function registerAiIpc(): void {
  attachElectronAiProvider({
    ipcMain,
    settingsPath: SETTINGS_PATH(),
    ownedChannels: backendOwnedDocsChannels,
    openExternal: (url) => void shell.openExternal(url),
    messages: aiProviderMessages(),
    onShutdown: (shutdown) => app.once('before-quit', shutdown),
    context: {
      broadcast: (channel, payload) => {
        for (const contents of webContents.getAllWebContents()) {
          if (!contents.isDestroyed()) contents.send(channel, payload)
        }
      },
    },
  })

}

/**
 * Fired when a save lands on a new path (save-as / first silent save). The shell
 * uses it to sync the tab title/path, record recents and apply a pending project —
 * same contract as the sheets/slides opened hooks. Never called standalone.
 * Returns the final path when the shell filed the new file into a Home folder.
 */
let fileSavedHook: ((wc: WebContents, filePath: string) => string | void) | null = null

export function setDocsFileSavedHook(
  hook: (wc: WebContents, filePath: string) => string | void,
): void {
  fileSavedHook = hook
}

function notifyFileSaved(wc: WebContents, filePath: string): string {
  const moved = fileSavedHook ? fileSavedHook(wc, filePath) : undefined
  return typeof moved === 'string' && moved ? moved : filePath
}

export async function completeBackendSavedDocument(
  wcId: number,
  document: { path: string; hash: string; encrypted: boolean },
): Promise<string> {
  const filePath = resolve(document.path)
  if (tornDownWcIds.has(wcId)) return filePath
  allowDocWrite(wcId, filePath)
  rememberOpenDoc(wcId, filePath)
  if (tornDownWcIds.has(wcId)) return filePath
  docsBackendSessionHooks?.adoptOpenedDocument(wcId, { ...document, path: filePath })
  const contents = webContents.fromId(wcId)
  if (!contents || contents.isDestroyed()) return filePath
  return notifyFileSaved(contents, filePath)
}

export function authorizeBackendSaveAsExport(wcId: number, filePath: string): boolean {
  if (tornDownWcIds.has(wcId)) return false
  allowPdfWrite(wcId, filePath)
  return true
}

/**
 * Fired when a docx is opened INSIDE an existing tab (File > Open dialog or an
 * explicit path open). Sheets and slides have had this hook from the start;
 * docs only synced the tab on save-as/first-save, so a file opened into an
 * untitled tab kept the "Untitled Document" tab title until a save landed on a
 * NEW path — which a plain Ctrl+S to the original file never does (r115).
 */
let fileOpenedHook: ((wcId: number, filePath: string) => void) | null = null

interface DocsBackendSessionHooks {
  openDocument(wcId: number, filePath: string, password?: string): Promise<unknown>
  adoptOpenedDocument(
    wcId: number,
    document: { path: string; hash: string; encrypted: boolean },
  ): void
  closeRenderer(wcId: number,discardRecovery:boolean): void
  renameOpenedDocument(wcId: number, oldPath: string, newPath: string): void
}

let docsBackendSessionHooks: DocsBackendSessionHooks | null = null

export function setDocsBackendSessionHooks(hooks: DocsBackendSessionHooks): void {
  docsBackendSessionHooks = hooks
}

/**
 * Complete the Docs-side bookkeeping when backend-core opens a document. Core
 * owns the bytes and password state, while this module maintains the Electron
 * renderer's file grants and tab hook.
 */
export async function adoptBackendOpenedDocument(
  wcId: number,
  document: { path: string; hash: string; encrypted: boolean },
): Promise<void> {
  const filePath = resolve(document.path)
  if (tornDownWcIds.has(wcId)) return
  const info = await stat(filePath).catch(() => null)
  if (!info?.isFile() || tornDownWcIds.has(wcId)) return
  if (tornDownWcIds.has(wcId)) return
  allowDocWrite(wcId, filePath)
  rememberOpenDoc(wcId, filePath)
  if (tornDownWcIds.has(wcId)) return
  docsBackendSessionHooks?.adoptOpenedDocument(wcId, { ...document, path: filePath })
  fileOpenedHook?.(wcId, filePath)
}

export function setDocsFileOpenedHook(hook: (wcId: number, filePath: string) => void): void {
  fileOpenedHook = hook
}

export function docsElectronHost(): Partial<EditorRuntimeServicesOptions> {
  return {
    canDocsWritePath,
    canOpenDocsPath,
    consumeDocsPendingOpen,
    openDocsResultTab(bytes) {
      const doc: ResultDoc = { bytes: Buffer.from(bytes) }
      if (shellHooks?.openResultDocTab) shellHooks.openResultDocTab(doc)
      else queueDocsResultDoc(createDocsWindow().webContents.id, doc)
    },
    htmlDocx: electronHtmlDocxHost,
    isDocsRendererTornDown,
    consumeDocsNewBlank,
    consumeDocsAiContent,
    consumeDocsHeadlessExport,
    openLinkSource: async (filePath) => {
      const extension = extname(filePath).slice(1).toLowerCase()
      if (OPENABLE_EXTENSIONS.includes(extension)) return (await shell.openPath(filePath)) === ''
      shell.showItemInFolder(filePath)
      return true
    },
    detachedWindowCount: () => shellHooks?.detachedWindowCount?.() ?? 0,
    systemLocale: () => app.getSystemLocale(),
    externalChangePrompt: docsExternalChangePrompt,
    recoveryPrompt: docsRecoveryPrompt,
    onDocsKeyOverridesChanged: (value) => {
      adoptDocsKeyOverrides(value)
      buildDocsMenu()
    },
    onDocsFileMoved: (_context, oldPath, newPath) => notifyDocsFileMoved(oldPath, newPath),
    docsDialogLabels: docsBackendDialogLabels,
    docsCloseLabels: () => {
      const labels = docsBackendDialogLabels()
      return {
        unsaved: labels.closeUnsavedMsg,
        unsavedDetail: labels.closeUnsavedDetail,
        noReply: labels.closeNoReplyMsg,
        noReplyDetail: labels.closeNoReplyDetail,
        save: labels.save,
        discard: labels.dontSave,
        cancel: labels.cancel,
        closeAnyway: labels.closeAnyway,
      }
    },
    docsAttachmentMessages,
    docsPdf: {
      labels: docsBackendDialogLabels,
      imageDirectory: (context) => context.transport === 'electron' ? process.env.GENOFFICE_TEST_EXPORT_DIR : undefined,
      canExportPath: (context,path) => context.transport === 'electron' && typeof context.senderId === 'number' && canPdfWrite(context.senderId,path),
      onExported: (context,path) => { if(context.transport === 'electron') openGeneratedFile(path) },
    },
    docsFiles: {
      labels: docsBackendDialogLabels,
      thumbnail: (context, preview, printed) =>
        context.transport === 'electron' && typeof context.senderId === 'number'
          ? captureDocsTemplateThumbnail(context.senderId, preview, printed)
          : Promise.resolve(null),
      canExportPath: (context, path) =>
        context.transport === 'electron' &&
        typeof context.senderId === 'number' &&
        canPdfWrite(context.senderId, path),
      onExported: (context, path) => {
        if (context.transport === 'electron') openGeneratedFile(path)
      },
      confirmLegacyTemplate: (context, path) => {
        if (context.transport === 'electron' && typeof context.senderId === 'number') {
          return confirmDocsLegacyTemplate(context.senderId, path)
        }
        return (
          context.dialog
            ?.showMessageBox({
              type: 'warning',
              message: 'Convert this Word 97-2003 template?',
              detail: 'Some formatting may change during conversion.',
              buttons: ['Continue', 'Cancel'],
              cancelId: 1,
            })
            .then((result) => result.response === 0) ?? Promise.resolve(false)
        )
      },
    },
    canReadDocsAttachmentPath: (context, path) =>
      context.transport === 'electron' &&
      typeof context.senderId === 'number' &&
      canDocsAttachmentPath(context.senderId, path),
    canDocsSaveToPath: (context, filePath) =>
      context.transport === 'electron' &&
      typeof context.senderId === 'number' &&
      canDocsWritePath(context.senderId, filePath),
    onDocsOpened: (context, document) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? adoptBackendOpenedDocument(context.senderId, document)
        : undefined,
    shouldArchiveOriginal: (path) => !isHiddenExportPath(path),
    docsSaveAsDialogOptions,
    docsSaveImageDialog: async (context, fileName) => {
      if (context.transport !== 'electron' || typeof context.senderId !== 'number') return null
      const sender = webContents.fromId(context.senderId)
      if (!sender) return null
      const host = BrowserWindow.fromWebContents(sender)
      const ext = fileName.slice(fileName.lastIndexOf('.') + 1) || 'png'
      const picked = await showSaveDialogWithMemory(
        dialog,
        host,
        {
          title: 'Save Image As',
          defaultPath: fileName,
          filters: [{ name: ext.toUpperCase(), extensions: [ext] }],
        },
        defaultSaveDir(),
      )
      return picked.canceled ? null : (picked.filePath ?? null)
    },
    docsSaveAsExportFormat,
    onDocsExportSelected: (context, filePath) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? authorizeBackendSaveAsExport(context.senderId, filePath)
        : false,
    onDocsSaved: (context, document) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? completeBackendSavedDocument(context.senderId, document)
        : undefined,

  }
}
export function docsElectronTools(contents?:WebContents): Pick<ApiContext,'writeClipboardImage'|'spellChecker'|'persistIgnoredSpellWords'> {
  return {
        writeClipboardImage: ({ dataBase64, html }) => {
          const image = nativeImage.createFromBuffer(Buffer.from(dataBase64, 'base64'))
          if (image.isEmpty()) return false
          clipboard.write({ image, html })
          return true
        },
        spellChecker: {
          followsTextLanguage: process.platform !== 'darwin',
          addWord: (word) => contents?.session.addWordToSpellCheckerDictionary(word) ?? false,
          removeWord: (word) => {
            contents?.session.removeWordFromSpellCheckerDictionary(word)
          },
          replaceMisspelling: (word) => contents?.replaceMisspelling(word),
          activeLanguages: () => contents?.session.getSpellCheckerLanguages() ?? [],
          availableLanguages: () => contents?.session.availableSpellCheckerLanguages ?? [],
          setLanguages: (languages) => contents?.session.setSpellCheckerLanguages(languages),
        },
        persistIgnoredSpellWords: (words) =>
          atomicWriteFile(
            join(app.getPath('userData'), 'spell-ignored.json'),
            Buffer.from(JSON.stringify(words)),
          ),
  }
}
  const docsRendererControllers = new WeakMap<WebContents, AbortController>()
  const docsContextForRenderer = (senderId: number) => {
    const contents = webContents.fromId(senderId)
    let controller: AbortController
    if (contents) {
      const existing = docsRendererControllers.get(contents)
      if (existing) {
        controller = existing
      } else {
        controller = new AbortController()
        docsRendererControllers.set(contents, controller)
        contents.once('destroyed', () => controller.abort())
      }
      if (contents.isDestroyed()) controller.abort()
    } else {
      controller = new AbortController()
    }
    const parent =
      contents && !contents.isDestroyed()
        ? BrowserWindow.fromWebContents(contents)
        : BrowserWindow.getFocusedWindow()
    return {
      transport: 'electron' as const,
      senderId,
      meta: { url: contents?.getURL() ?? '/docs/' },
      signal: controller.signal,
      handoffBytes: (bytes: Uint8Array) => handOffBytes(Buffer.from(bytes)),
      dialog:docsFileDialogs(parent??undefined),
    }
  }

export function connectDocsBackend(core:BackendCore,editorRuntime:Pick<ReturnType<typeof registerDocsServices>,'docs'|'docsClose'>):void{
  setDocsBackendSessionHooks({
    openDocument: (senderId, filePath, password) =>
      editorRuntime.docs.openDocsDocument(docsContextForRenderer(senderId), filePath, password),
    adoptOpenedDocument: (senderId, document) =>
      editorRuntime.docs.adoptDocsOpenedDocument(docsContextForRenderer(senderId), document),
    closeRenderer: (senderId,discardRecovery) => {
      const context=docsContextForRenderer(senderId)
      editorRuntime.docs.closeRenderer(context,discardRecovery)
      void core.invoke('docs:spell-reset-ignored',undefined,{...context,...docsElectronTools(webContents.fromId(senderId))}).catch(()=>{})
    },
    renameOpenedDocument: (senderId, oldPath, newPath) =>
      editorRuntime.docs.renameDocsOpenedDocument(
        docsContextForRenderer(senderId),
        oldPath,
        newPath,
      ),
  })
  docsClose=editorRuntime.docsClose
}
function attachStandaloneDocs(){
  const core=new BackendCore()
  const services=registerDocsServices(core,{
    ...docsElectronHost(),library:getLibrary(),userDataDir:app.getPath('userData'),defaultSaveDir,uniquePath:uniquePathIn,
    authorName:()=>configuredAuthorName(app),createDocument:request=>createAiDocument(request as CreateDocumentRequest),
    onAttachmentPathsGranted:(context,paths)=>{if(typeof context.senderId==='number')sharedPathGrants().grant(context.senderId,paths)},
  })
  const userDataDir=app.getPath('userData')
  registerProjectService(core, { userDataDir })
  registerEditorRecentService(core,{library:getLibrary(),userDataDir})
  core.register('app:get-language',()=>getUiLang())
  setDocsBackendOwnedChannels(core.methods())
  connectDocsBackend(core,services)
  app.once('before-quit',()=>void services.close())
  attachElectronBackend({core,ipcMain,contextForEvent:({sender})=>{
    const contents=sender as WebContents|undefined
    return {...docsElectronTools(contents),dialog:docsFileDialogs(contents?BrowserWindow.fromWebContents(contents)??undefined:undefined),
      openFile:async path=>(await shell.openPath(path))==='',openExternal:url=>shell.openExternal(url),
      handoffBytes:bytes=>handOffBytes(Buffer.from(bytes)),
      broadcast:(channel,payload)=>{for(const wc of webContents.getAllWebContents())if(!wc.isDestroyed())wc.send(channel,payload)}
    }
  }})
}

/** document/attachment/window IPC (everything except the AI proxy above) */
export function registerDocsIpc(): void {
  if(!docsBackendSessionHooks)attachStandaloneDocs()
  void app.whenReady().then(registerLazyMediaProtocol)
  // Node fetch (undici) direct connections get reset under VPN/tun setups; retry over Chromium's stack
  setRescueFetch((url, init) => net.fetch(url, init))
  setAiUserAgent(`GenOffice/${app.getVersion()}`)

  configureMetricsCache(userDataPath('font-metrics'))
  ipcMain.on('docs:headless-export-done', (event, result: unknown) => {
    const settle = headlessExportWaiters.get(event.sender.id)
    if (!settle) return
    headlessExportWaiters.delete(event.sender.id)
    const state = result as { ok?: unknown; error?: unknown } | null
    settle({
      ok: state?.ok === true,
      ...(typeof state?.error === 'string' ? { error: state.error } : {}),
    })
  })

  // The document body draws its own React context menu, but Chromium's
  // misspelling + suggestions for the clicked word only surface in the main
  // process `context-menu` event. The renderer claims each body right-click
  // synchronously from its DOM handler, i.e. before Blink requests the menu,
  // so claims and events arrive in the same order: a claimed click gets its
  // data forwarded and no native menu, anything else (header/footer surfaces,
  // inputs) pops the native menu as before.
  const ctxMenuClaims = new Map<number, ClickClaims>()
  ipcMain.on('docs:context-menu-claim', (event, seq: unknown) => {
    event.returnValue = true
    if (typeof seq !== 'number') return
    let claims = ctxMenuClaims.get(event.sender.id)
    if (!claims) {
      claims = new ClickClaims()
      ctxMenuClaims.set(event.sender.id, claims)
    }
    claims.claim(seq, Date.now())
  })
  ipcMain.on('docs:context-menu-arm', (event) => {
    const wc = event.sender
    setContextMenuInterceptor(app, wc, (contents, params) => {
      if (contents.isDestroyed() || tornDownWcIds.has(contents.id)) return Promise.resolve(false)
      const seq = ctxMenuClaims.get(contents.id)?.take(Date.now()) ?? null
      if (seq !== null) {
        const request: ContextMenuRequest = {
          seq,
          misspelledWord: params.misspelledWord,
          suggestions: params.dictionarySuggestions,
        }
        contents.send('docs:context-menu', request)
      }
      return Promise.resolve(seq !== null)
    })
    wc.once('destroyed', () => {
      setContextMenuInterceptor(app, wc, null)
      ctxMenuClaims.delete(wc.id)
    })
  })
  void app.whenReady().then(() => {
    const orphans = readJson<string[]>(SPELL_IGNORED_PATH(), [])
    for (const w of orphans) session.defaultSession.removeWordFromSpellCheckerDictionary(w)
    if (orphans.length) writeJsonAtomic(SPELL_IGNORED_PATH(),[])
  })

  const printScale = (scale?: number) =>
    typeof scale === 'number' && Number.isFinite(scale) && scale > 0 && scale !== 1
      ? { scaleFactor: Math.round(scale * 100) }
      : {}

  registerDocsIpcHandler('docs:printers', async (event) => {
    const printers = await event.sender.getPrintersAsync()
    return printers.map((p) => ({ name: p.name, displayName: p.displayName || p.name }))
  })

  registerDocsIpcHandler(
    'docs:print',
    async (event, scale?: number, job?: unknown, paper?: unknown) => {
      // print the calling tab's own content; zero margins — the docx page padding provides them.
      // Resolves when the system dialog is dismissed (or the silent job is queued); the print
      // dialog stays open on cancel (ok=false without error) and surfaces real failures.
      const printOpts = {
        margins: { marginType: 'none' as const },
        ...printScale(scale),
        ...printJobOptions(job),
        // the document's own paper: Chromium prints on Letter unless the job
        // states one, and an A4 sheet on Letter is taller than the paper — it
        // splits in two, so the printed page loses its bottom (genoffice#2563)
        ...printPaperOption(paper),
      }
      // A named printer prints silently, and Chromium's silent print on macOS
      // can drop the job outright — no queue entry, no callback error
      // (genoffice#2347). Route those jobs through CUPS instead: printToPDF
      // bakes the pages at the document's own paper size, and lp spools a
      // real job whose queue state and failures are diagnosable.
      if (process.platform === 'darwin' && printOpts.silent) {
        const geometry = validPrintPaper(paper)
        const printed = await event.sender.printToPDF({
          printBackground: true,
          margins: { top: 0, bottom: 0, left: 0, right: 0 },
          ...(geometry
            ? {
                pageSize: {
                  width: geometry.widthTwips / TWIPS_PER_INCH,
                  height: geometry.heightTwips / TWIPS_PER_INCH,
                },
              }
            : {}),
          ...printScaleOption(scale),
        })
        return printPdfViaCups(printed, printOpts)
      }
      return new Promise<{ ok: boolean; error?: string }>((resolve) => {
        event.sender.print(printOpts, (success, failureReason) => {
          resolve(printOutcome(success, failureReason, printOpts.silent))
        })
      })
    },
  )
  registerDocsIpcHandler('docs:capture-window', async (event) => {
    try {
      const image = await event.sender.capturePage()
      return image.isEmpty()
        ? null
        : `data:image/jpeg;base64,${image.toJPEG(80).toString('base64')}`
    } catch {
      return null
    }
  })

  registerDocsIpcHandler('docs:collect-print-garbage', async (event) => {
    const wc = event.sender
    if (wc.isDestroyed() || wc.debugger.isAttached()) return
    try {
      wc.debugger.attach('1.3')
      await wc.debugger.sendCommand('HeapProfiler.collectGarbage')
    } catch {
      /* DevTools holds the debugger */
    } finally {
      try {
        if (!wc.isDestroyed() && wc.debugger.isAttached()) wc.debugger.detach()
      } catch {
        /* already gone */
      }
    }
  })
  registerDocsIpcHandler('win:new', (event, openPath: string | null) => {
    // the only legitimate argument is this view's own open document
    if (
      openPath !== null &&
      openPath !== undefined &&
      openDocByWc.get(event.sender.id) !== openPath
    )
      return
    // A pathless new tab/window starts as a blank document, not the start screen
    const path = openPath ?? undefined
    if (shellHooks) shellHooks.openTab(path, path ? undefined : { newBlank: true })
    else {
      const win = createDocsWindow(path)
      if (!path) markDocsNewBlank(win.webContents.id)
    }
  })

  registerDocsIpcHandler('win:list', (): DocsTabInfo[] => {
    if (shellHooks) return shellHooks.listTabs()
    return BrowserWindow.getAllWindows().map((w) => ({
      id: String(w.id),
      title: w.getTitle(),
      focused: w.isFocused(),
    }))
  })

  registerDocsIpcHandler('win:arrange-all', (event) => {
    if (shellHooks?.arrangeAll) {
      shellHooks.arrangeAll(event.sender)
      return
    }
    const from = BrowserWindow.fromWebContents(event.sender)
    if (!from) return
    const others = BrowserWindow.getAllWindows().filter((w) => w !== from && w.isVisible())
    tileWindows([from, ...others], screen.getDisplayMatching(from.getBounds()).workArea)
    from.focus()
  })

  // standalone windows have no tab strip to return to
  registerDocsIpcHandler('win:gather', (event) => shellHooks?.gatherWindows?.(event.sender))

  registerDocsIpcHandler('win:focus', (_event, id: string) => {
    if (shellHooks) {
      shellHooks.focusTab(id)
      return
    }
    const win = BrowserWindow.fromId(Number(id))
    if (!win) return
    if (win.isMinimized()) win.restore()
    win.show()
    win.focus()
  })
}

/** hooks injected by the shell in tab mode; standalone mode leaves these unset
 * and falls back to real multi-BrowserWindow behavior. */
interface DocsShellHooks {
  openTab(openPath?: string, options?: { newBlank?: boolean }): void
  /** open a blank docs tab that consumes the queued AI content on boot (create_document) */
  openAiDocTab?(content: AiDocContent): void
  /** open a docs tab that shows a made document untitled */
  openResultDocTab?(doc: ResultDoc): void
  listTabs(): DocsTabInfo[]
  focusTab(id: string): void
  arrangeAll?(from: WebContents): void
  /** detached Docs windows become tabs of the shell window again */
  gatherWindows?(from: WebContents): void
  detachedWindowCount?(): number
  /** the shell window while it shows a Docs tab, and the Docs windows dragged out of it */
  docsWindows?(): BrowserWindow[]
  /** closes the calling tab instead of the whole shell window (Cmd+W / role:'close') */
  closeActiveTab(): void
  /** Shell router used to open exported PDFs in a new GenOffice tab. */
  openGeneratedPath?(path: string): boolean
  /** the open document's file was renamed or moved: recents, tabs and the views follow it */
  fileMoved?(oldPath: string, newPath: string): void
}
let shellHooks: DocsShellHooks | null = null
export function setDocsShellHooks(hooks: DocsShellHooks | null): void {
  shellHooks = hooks
}

export function notifyDocsFileMoved(oldPath: string, newPath: string): void {
  shellHooks?.fileMoved?.(oldPath, newPath)
}

/** After writing an exported/AI-generated file: open it in the right tab
 * (shell) or reveal it in the folder (standalone). Tab-opening failure must
 * not report the write itself as failed — the file is already persisted. */
function openGeneratedFile(path: string): void {
  // Headless export has no tab strip and no user: revealing the file in Finder
  // would be the only visible effect of a run that must stay silent.
  if (isHeadlessMode()) return
  try {
    if (shellHooks?.openGeneratedPath?.(path)) return
  } catch (err) {
    console.warn('[docs] Failed to open generated file:', err)
  }
  shell.showItemInFolder(path)
}

/** Pick a safe file-name stem for an AI-created document. */
export function sanitizeAiDocFileBase(title: string): string {
  return sanitizeGeneratedDocumentName(title)
}

export function docsBackendDialogLabels() {
  return {
    openDocument: tm('dlgOpenDoc'),
    saveAs: tm('dlgSaveAs'),
    moveDocument: tm('menuMove').replace(/…$/, ''),
    chooseDataSource: tm('dlgMergeDataSource'),
    chooseExportFolder: tm('dlgPickExportDir'),
    insertImage: tm('dlgInsertImage'),
    filterWord: tm('filterWord'),
    filterTheme: tm('filterTheme'),
    filterImages: tm('filterImages'),
    filterMergeDataSource: tm('filterMergeDataSource'),
    exportPdf: tm('dlgExportPdf'),
    exportHtml: tm('dlgExportHtml'),
    exportMarkdown: tm('dlgExportMarkdown'),
    closeUnsavedMsg: tm('closeUnsavedMsg'),
    closeUnsavedDetail: tm('closeUnsavedDetail'),
    closeNoReplyMsg: tm('closeNoReplyMsg'),
    closeNoReplyDetail: tm('closeNoReplyDetail'),
    dontSave: tm('btnDontSave'),
    closeAnyway: tm('btnCloseAnyway'),
    cancel: tm('btnCancel'),
    save: tm('menuSave'),
  }
}

/**
 * AI create_document: build a new standalone file in the default folder and
 * open it in a new tab. docx routes through a fresh blank docs tab that
 * inserts the queued content on boot and saves itself (the full-fidelity
 * HTML → docx conversion lives in the docs renderer); pdf and md are written
 * directly here. Also called by other apps' mains via shell-wired hooks.
 */
export async function createAiDocument(
  request: CreateDocumentRequest,
): Promise<CreateDocumentResult> {
  return createGeneratedDocument(request, {
    defaultDirectory: defaultSaveDir,
    uniquePath: uniquePathIn,
    createDocxInEditor: async (title, html) => {
      const payload: AiDocContent = { title, html }
      if (shellHooks?.openAiDocTab) shellHooks.openAiDocTab(payload)
      else {
        const win = createDocsWindow(undefined)
        markDocsNewBlank(win.webContents.id)
        queueDocsAiContent(win.webContents.id, payload)
      }
      return { ok: true }
    },
    renderPdf: (title, html) =>
      printHtmlToPdf(
        html,
        () =>
          new BrowserWindow({ show: false, webPreferences: { sandbox: true, javascript: false } }),
      ),
    openCreated: openGeneratedFile,
  })
}

// ---- application menu ----

function sendCommand(command: MenuCommand, payload?: string): void {
  activeDocsWebContents()?.send('menu:command', command, payload)
}

/**
 * Per-tab View-menu toggle state (AI Sidebar / Dark Mode), reported by each
 * renderer whenever it changes. The template can't hardcode `checked` — the
 * state lives in the renderer and differs per tab — so builds read the active
 * tab's last report, and reports from the active tab patch the built menu in
 * place (buildDocsMenu also re-runs on every tab focus switch).
 * Defaults mirror the renderer's initial state: sidebar shown, light canvas.
 */
const commandStateByWebContents = new Map<number, CommandMenuState>()

function activeCommandState(): CommandMenuState {
  const id = activeDocsWebContents()?.id
  return (
    (id !== undefined ? commandStateByWebContents.get(id) : undefined) ?? {
      checked: ['toggle-ai'],
      disabled: [],
    }
  )
}

const KEYBOARD_PATH = () => userDataPath('docs-keyboard.json')
let keyOverrides: KeyOverrides | null = null

function userKeyOverrides(): KeyOverrides {
  keyOverrides ??= sanitizeKeyOverrides(
    readJson<unknown>(KEYBOARD_PATH(), {}),
    process.platform === 'darwin',
  )
  return keyOverrides
}

export function sanitizeDocsKeyOverrides(value: unknown): KeyOverrides {
  return sanitizeKeyOverrides(value, process.platform === 'darwin')
}

export function adoptDocsKeyOverrides(value: unknown): void {
  keyOverrides = sanitizeDocsKeyOverrides(value)
}

/** the assignments of a window whose document carries keys of its own: the machine's with the document's laid over */
const docKeyOverridesByWebContents = new Map<number, KeyOverrides>()

/** what the menu bar shows: the keys in force in the window it acts on */
function menuKeyOverrides(): KeyOverrides {
  const id = activeDocsWebContents()?.id
  return (id !== undefined ? docKeyOverridesByWebContents.get(id) : undefined) ?? userKeyOverrides()
}

/** commands with an item of their own in the menu bar, which is where their chord shows */
const OWN_MENU_ITEM: ReadonlySet<string> = (() => {
  const ids = new Set<string>(['shortcuts'])
  const walk = (nodes: readonly MenuNode[]) => {
    for (const node of nodes) {
      if (typeof node === 'string') ids.add(node)
      else if ('submenu' in node) walk(node.items)
    }
  }
  for (const top of DOCS_MENU) walk(top.items)
  return ids
})()

const COMMAND_ITEM_ID = 'docs-cmd:'

/** every live menu item of a command (one command can sit in more than one menu) */
function commandMenuItems(
  menu: Menu,
  into = new Map<string, MenuItem[]>(),
): Map<string, MenuItem[]> {
  for (const item of menu.items) {
    if (item.id?.startsWith(COMMAND_ITEM_ID)) {
      const id = item.id.slice(COMMAND_ITEM_ID.length)
      into.set(id, [...(into.get(id) ?? []), item])
    }
    if (item.submenu) commandMenuItems(item.submenu, into)
  }
  return into
}

/** shell-injected items appended to the File menu (e.g. Back to Home); persists
 * across the internal rebuilds pushRecent() triggers */
let extraFileMenuItems: MenuItemConstructorOptions[] = []

export function setDocsExtraFileMenuItems(items: MenuItemConstructorOptions[]): void {
  extraFileMenuItems = items
}

/** Shell-installed gate: inside the shell the docs menu may only take over the
 * application menu while a docs tab is active — internal rebuilds (pushRecent
 * after opening/saving any file) must not clobber another tab's menu.
 * The standalone docs app registers no gate and always installs. */
let docsMenuGate: (() => boolean) | null = null

export function setDocsMenuGate(gate: () => boolean): void {
  docsMenuGate = gate
}

/**
 * Shell-installed: what the shell adds to every tab's menu after it is built.
 * The menu is also rebuilt from here (a label that changed, a new recent
 * file), and those rebuilds have to end up with the same additions.
 */
let docsMenuDecorator: (() => void) | null = null

export function setDocsMenuDecorator(decorate: () => void): void {
  docsMenuDecorator = decorate
}

export function buildDocsMenu(): void {
  if (docsMenuGate && !docsMenuGate()) return
  const isMac = process.platform === 'darwin'
  const state = activeCommandState()
  /** ties a menu item to its command, so state reports reach it */
  const stateOf = (id: CommandId): MenuItemConstructorOptions => ({
    id: COMMAND_ITEM_ID + id,
    ...(state.disabled.includes(id) ? { enabled: false } : {}),
  })
  const redoLabel = state.redoName ? tm('menuRedoNamed', { name: state.redoName }) : tm('menuRedo')
  const cmd = (id: CommandId, labelKey?: MainKey, payload?: string): MenuItemConstructorOptions => {
    const def: CommandDef = COMMANDS[id]
    const item: MenuItemConstructorOptions = {
      ...stateOf(id),
      label: tm(labelKey ?? (def.menuKey as MainKey)),
    }
    // no role here: Electron ignores click on a role item, and the click has to
    // arm the renderer's plain-paste flag before the paste (genoffice#2856)
    if (id === 'paste-match-style') {
      const builtIn = isMac ? 'CmdOrCtrl+Alt+Shift+V' : 'CmdOrCtrl+Shift+V'
      const accelerator = menuAccelerator(menuKeyOverrides(), bindingId(id), builtIn)
      return {
        ...item,
        ...(accelerator ? { accelerator } : {}),
        click: () => armAndPastePlain(),
      }
    }
    // a role item is carried out natively by whatever text target has the focus
    if (def.role) return { ...item, role: def.role }
    if (id === 'repeat' && state.repeat)
      item.label = state.repeat === 'redo' ? redoLabel : tm('menuRepeat')
    if (id === 'undo' && state.undoName) item.label = tm('menuUndoNamed', { name: state.undoName })
    if (id === 'redo') item.label = redoLabel
    // a command listed a second time under another label leaves the chord to its own item
    const ownAccelerator = labelKey ? undefined : def.accelerator
    const builtIn =
      typeof ownAccelerator === 'object' ? ownAccelerator[isMac ? 'mac' : 'other'] : ownAccelerator
    const showsChord = !labelKey || !!payload || !OWN_MENU_ITEM.has(id)
    const accelerator = showsChord
      ? menuAccelerator(menuKeyOverrides(), bindingId(id, payload), builtIn)
      : undefined
    return {
      ...item,
      ...(accelerator ? { accelerator } : {}),
      ...(def.toggle ? { type: 'checkbox' as const, checked: state.checked.includes(id) } : {}),
      click: () => sendCommand(id as MenuCommand, payload),
    }
  }
  // Opening a menu must not trigger an automount; validate when the user opens a file.
  const recent = readRecentFiles().slice(0, 10)

  const recentSubmenu: MenuItemConstructorOptions[] =
    recent.length > 0
      ? recent.map((p) => ({
          label: basename(p),
          sublabel: isMac ? undefined : p,
          toolTip: p,
          click: () => sendCommand('open-path', p),
        }))
      : [{ label: tm('menuNoRecent'), enabled: false }]

  const labels = appMenuLabels(getUiLang())
  // ⌘, opens the Docs preferences as Word's does; the suite's Settings sit beside it
  const preferenceItems: MenuItemConstructorOptions[] = [
    {
      label: tm('menuPreferences'),
      accelerator: 'CmdOrCtrl+,',
      click: () => sendCommand('preferences'),
    },
    ...(hasSettingsInvoker() ? [{ ...settingsMenuItem(labels), accelerator: undefined }] : []),
  ]
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: preferenceItems,
  })
  const slots: Record<MenuSlot, MenuItemConstructorOptions[]> = {
    'new-window': [
      {
        label: tm('menuNewWindow'),
        // Word for Mac has no chord here: ⇧⌘N is its Normal style
        ...(isMac ? {} : { accelerator: 'Shift+CmdOrCtrl+N' }),
        click: () => {
          if (shellHooks) shellHooks.openTab(undefined, { newBlank: true })
          else markDocsNewBlank(createDocsWindow().webContents.id)
        },
      },
    ],
    'open-recent': [
      {
        label: tm('menuOpenRecent'),
        submenu: [
          ...recentSubmenu,
          { type: 'separator' },
          {
            label: tm('menuRecentMore'),
            // Open's second chord, shown here while Open still has it
            ...(keepsAccelerator(menuKeyOverrides(), 'open', 'Shift+CmdOrCtrl+O', isMac)
              ? { accelerator: 'Shift+CmdOrCtrl+O' }
              : {}),
            click: () => sendCommand('open'),
          },
        ],
      },
    ],
    'extra-file-items':
      extraFileMenuItems.length > 0 ? [{ type: 'separator' }, ...extraFileMenuItems] : [],
    close: [
      shellHooks
        ? {
            label: tm('menuClose'),
            accelerator: 'CmdOrCtrl+W',
            click: () => shellHooks?.closeActiveTab(),
          }
        : { role: 'close', label: tm('menuClose') },
    ],
    'name-with-ai': [
      {
        ...stateOf('name-with-ai'),
        label: labels.nameWithAi,
        click: () => sendCommand('name-with-ai'),
      },
    ],
    'zoom-presets': [500, 200, 150, 125, 100, 75, 50, 25, 10].map((pct) => ({
      ...stateOf('zoom-set'),
      label: `${pct}%`,
      click: () => sendCommand('zoom-set', String(pct)),
    })),
    'settings-off-mac': isMac ? [] : preferenceItems,
    'dev-tools': isDev ? [toggleDevToolsItem(appMenuLabels(getUiLang()))] : [],
    // macOS keeps its own Minimize / Zoom / Bring All to Front; Windows has no Zoom or Front
    'window-head': isMac
      ? [{ role: 'minimize', label: labels.minimize }, { role: 'zoom' }]
      : [{ label: labels.minimize, click: (_item, win) => win?.minimize() }],
    'window-tail': isMac
      ? [
          { role: 'front' },
          { label: tm('menuMinimizeAll'), click: () => docsWindows().forEach((w) => w.minimize()) },
          { label: tm('menuZoomAll'), click: zoomAllWindows },
        ]
      : [{ label: labels.closeWindow, click: (_item, win) => win?.close() }],
  }
  const build = (nodes: readonly MenuNode<MainKey>[]): MenuItemConstructorOptions[] =>
    nodes.flatMap((node): MenuItemConstructorOptions[] => {
      if (node === '---') return [{ type: 'separator' }]
      if (typeof node === 'string') return [cmd(node)]
      if ('slot' in node) return slots[node.slot]
      if ('cmd' in node) return [cmd(node.cmd, node.label, node.payload)]
      if ('role' in node) return [{ role: node.role, label: tm(node.label) }]
      return [{ label: tm(node.submenu), submenu: build(node.items) }]
    })
  const layout: readonly MenuTop<MainKey>[] = DOCS_MENU
  const template: MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    ...layout.map((top): MenuItemConstructorOptions => ({
      label: tm(top.label),
      ...(top.role && isMac ? { role: top.role } : {}),
      submenu: build(top.items),
    })),
    {
      label: tm('menuHelp'),
      role: 'help',
      submenu: [
        cmd('shortcuts'),
        { type: 'separator' },
        checkUpdatesMenuItem(appMenuLabels(getUiLang())),
        aboutMenuItem(appMenuLabels(getUiLang())),
      ],
    },
  ]

  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
  docsMenuDecorator?.()
}

// ---- headless export ----

/** hidden export windows: webContents id -> what the renderer must write */
const headlessExportTargets = new Map<number, HeadlessExportTarget>()
export function consumeDocsHeadlessExport(wcId: number): HeadlessExportTarget | null {
  const target = headlessExportTargets.get(wcId) ?? null
  headlessExportTargets.delete(wcId)
  return target
}
/** settled by 'docs:headless-export-done' (or by the renderer dying) */
const headlessExportWaiters = new Map<number, (result: HeadlessExportReport) => void>()

interface HeadlessExportReport {
  ok: boolean
  error?: string
}

/**
 * Render `input` to `outPath` (as PDF or standalone HTML) with no visible window.
 *
 * The window is wired exactly like createDocsWindow's (same preload, sandbox
 * and `backgroundThrottling: false`) and the document rides the normal
 * pending-open queue, so the renderer runs its usual load -> paginate ->
 * export pipeline; only the save dialog is skipped, by pre-authorizing
 * `outPath` the way a dialog would. Rejects with the renderer's reason when
 * the export fails or the deadline passes.
 */
export async function exportDocsHeadless(
  input: string,
  outPath: string,
  format: HeadlessExportFormat = 'pdf',
  timeoutMs = 300_000,
): Promise<void> {
  const win = new BrowserWindow({
    show: false,
    width: 1360,
    height: 900,
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  const wcId = win.webContents.id
  pendingWindowOpens.set(wcId, input)
  headlessExportTargets.set(wcId, { outPath, format })
  allowPdfWrite(wcId, outPath)
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    const report = await new Promise<HeadlessExportReport>((resolve) => {
      headlessExportWaiters.set(wcId, resolve)
      win.webContents.on('render-process-gone', (_event, details) =>
        resolve({ ok: false, error: `docs renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ ok: false, error: `docs export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      void win.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'docs'))
    })
    if (!report.ok) throw new Error(report.error ?? 'docs export failed')
  } finally {
    if (timer) clearTimeout(timer)
    headlessExportWaiters.delete(wcId)
    headlessExportTargets.delete(wcId)
    pendingWindowOpens.delete(wcId)
    if (!win.isDestroyed()) win.destroy()
  }
}

// ---- window ----

export function createDocsWindow(openPath?: string): BrowserWindow {
  const win = new BrowserWindow({
    width: 1360,
    height: 900,
    minWidth: 720,
    minHeight: 550,
    title: 'GenOffice Docs',
    // Word-like custom title bar (document name centered, quick-access buttons)
    ...(process.platform === 'darwin'
      ? { titleBarStyle: 'hiddenInset' as const }
      : {
          titleBarStyle: 'hidden' as const,
          titleBarOverlay: { color: '#ffffff', symbolColor: '#444444', height: 40 },
        }),
    // packaged builds embed the icon (build/icon.icns|ico); dev needs the file path
    ...(isDev && process.platform !== 'darwin'
      ? { icon: join(app.getAppPath(), 'build/icon.png') }
      : {}),
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })

  if (!mainWindow) {
    mainWindow = win
    rendererReady = false
  }
  // captured up front: webContents is already destroyed inside the 'closed' handler
  const webContentsId = win.webContents.id
  if (openPath) pendingWindowOpens.set(webContentsId, openPath)

  win.webContents.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url, { allowedProtocols: LINK_PROTOCOLS })
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })

  void win.loadURL(rendererUrl(runtime.rendererUrl, 'docs'))
  // close guard for standalone-window mode (tab mode goes through the same flow via the shell's tab-manager/window-close path)
  let closeConfirmed = false
  win.on('close', (event) => {
    if (closeConfirmed) return
    event.preventDefault()
    void requestDocsClose(win.webContents, win).then((proceed) => {
      if (proceed && !win.isDestroyed()) {
        closeConfirmed = true
        win.close()
      }
    })
  })
  win.on('closed', () => {
    pendingWindowOpens.delete(webContentsId)
    dropDocWriter(webContentsId)
    if (mainWindow === win) {
      mainWindow = BrowserWindow.getAllWindows().find((w) => w !== win) ?? null
      if (!mainWindow) rendererReady = false
    }
  })
  return win
}


ipcMain.on('docs:command-state', (event, value: unknown) => {
  const next = toCommandMenuState(value)
  if (!commandStateByWebContents.has(event.sender.id)) {
    const id = event.sender.id
    event.sender.once('destroyed', () => commandStateByWebContents.delete(id))
  }
  const previous = commandStateByWebContents.get(event.sender.id)
  commandStateByWebContents.set(event.sender.id, next)
  // patch the live menu only for the active tab; an inactive tab's state gets
  // picked up by the buildDocsMenu run its next focus triggers
  if (event.sender.id !== activeDocsWebContents()?.id) return
  // a built item's label cannot change, so the wording of Undo, Redo and Repeat takes a rebuild
  if (
    previous?.repeat !== next.repeat ||
    previous?.undoName !== next.undoName ||
    previous?.redoName !== next.redoName
  ) {
    buildDocsMenu()
    return
  }
  const menu = Menu.getApplicationMenu()
  if (!menu) return
  for (const [id, items] of commandMenuItems(menu)) {
    for (const item of items) {
      if (item.type === 'checkbox') item.checked = next.checked.includes(id as CommandId)
      item.enabled = !next.disabled.includes(id as CommandId)
    }
  }
})

ipcMain.on('docs:doc-key-overrides', (event, value: unknown) => {
  const id = event.sender.id
  if (value == null) {
    if (!docKeyOverridesByWebContents.delete(id)) return
  } else {
    if (!docKeyOverridesByWebContents.has(id))
      event.sender.once('destroyed', () => docKeyOverridesByWebContents.delete(id))
    docKeyOverridesByWebContents.set(id, sanitizeKeyOverrides(value, process.platform === 'darwin'))
  }
  if (id === activeDocsWebContents()?.id) buildDocsMenu()
})

// ── paste and match style (genoffice#2856) ──────────────────────────────────────────
// ⌥⇧⌘V / Ctrl+Shift+V must paste the clipboard's text literally, but the
// editor's Markdown paste lane turns plain text that looks like Markdown into
// headings and lists. So the menu item arms a one-shot plain-paste flag in the
// renderer before running the native paste: the renderer acks over IPC and
// only then does webContents.pasteAndMatchStyle() fire its paste event, which
// carries the plain-text flavor only. A renderer that never acks (no editor
// mounted yet) still pastes after a short wait — the flag expires on its own
// and pastes into plain text fields ignore it.

const PLAIN_PASTE_ACK_TIMEOUT_MS = 250
let plainPasteAckTimer: ReturnType<typeof setTimeout> | null = null

ipcMain.on('docs:paste-plain-armed', (event) => {
  if (event.sender.id !== activeDocsWebContents()?.id) return
  if (plainPasteAckTimer === null) return
  clearTimeout(plainPasteAckTimer)
  plainPasteAckTimer = null
  event.sender.pasteAndMatchStyle()
})

function armAndPastePlain(): void {
  const wc = activeDocsWebContents()
  if (!wc || wc.isDestroyed()) return
  if (plainPasteAckTimer !== null) clearTimeout(plainPasteAckTimer)
  plainPasteAckTimer = setTimeout(() => {
    plainPasteAckTimer = null
    if (!wc.isDestroyed()) wc.pasteAndMatchStyle()
  }, PLAIN_PASTE_ACK_TIMEOUT_MS)
  wc.send('docs:paste-plain')
}

let docsClose:ReturnType<typeof registerDocsServices>['docsClose'] | undefined
function docsCloseContext(contents:WebContents,parent?:BrowserWindow|null):ApiContext{
  const context=docsContextForRenderer(contents.id)
  return {...context,dialog:parent&&!parent.isDestroyed()?docsFileDialogs(parent):context.dialog,
    emit:(channel,payload)=>{if(!contents.isDestroyed())contents.send(channel,payload)}}
}
export async function docsQueryDirty(contents: WebContents): Promise<boolean> {
  if(contents.isDestroyed())return false
  return docsClose?(await docsClose.query(docsCloseContext(contents))).dirty:true
}
export async function requestDocsClose(contents:WebContents,parent?:BrowserWindow|null):Promise<boolean>{
  if(contents.isDestroyed())return true
  return docsClose?docsClose.confirm(docsCloseContext(contents,parent)):false
}

export function createDocsView(openPath?: string): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })

  if (openPath) pendingWindowOpens.set(view.webContents.id, openPath)

  view.webContents.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url, { allowedProtocols: LINK_PROTOCOLS })
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })

  // mode=tab: the shell's tab strip owns the traffic lights / caption buttons,
  // so the ribbon must not reserve space for them
  void view.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'docs', { mode: 'tab' }))
  // view.webContents becomes undefined after destroy, so grab the id beforehand
  const wcId = view.webContents.id
  view.webContents.once('destroyed', () => {
    pendingWindowOpens.delete(wcId)
    dropDocWriter(wcId)
  })
  return view
}

/** true when at least one docs window is open (shell menu switching) */
export function hasDocsWindow(): boolean {
  return mainWindow !== null
}

// ---- standalone lifecycle (apps/docs running on its own) ----

export function startDocsStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  // dev runs must not share the packaged app's userData (recent files, AI settings)
  // or its single-instance lock — otherwise `npm run dev` silently quits whenever
  // the installed GenOffice Docs is open and forwards its argv there instead.
  // AI_OFFICE_USER_DATA: E2E/screenshot runs isolate userData (and the
  // single-instance lock) so parallel automation sessions don't evict each other
  if (process.env.AI_OFFICE_USER_DATA) app.setPath('userData', process.env.AI_OFFICE_USER_DATA)
  else if (isDev) {
    // "GenOffice Docs Dev" carried a space, against the XDG one-token
    // convention (genoffice#1817); move the old profile once, as the shell does.
    const appData = app.getPath('appData')
    const devDir = join(appData, 'GenOffice-Docs-Dev')
    const oldDevDir = join(appData, 'GenOffice Docs Dev')
    let userData = devDir
    if (existsSync(oldDevDir) && !existsSync(devDir)) {
      try {
        renameSync(oldDevDir, devDir)
      } catch {
        // another dev instance holds the directory: keep using the old one so
        // the profile is not lost and the move is retried on the next launch
        userData = oldDevDir
      }
    }
    app.setPath('userData', userData)
  }

  const hasSingleInstanceLock = app.requestSingleInstanceLock()
  if (!hasSingleInstanceLock) {
    app.quit()
    return
  }

  app.on('open-file', (event, filePath) => {
    event.preventDefault()
    openExternalDocx(filePath)
  })

  app.on('second-instance', (_event, argv) => {
    openExternalDocx(findOpenableDocPath(argv))
    mainWindow?.show()
    mainWindow?.focus()
  })

  registerAiIpc()
  registerDocsIpc()

  app.whenReady().then(() => {
    installRendererProtocol({ docs: join(__dirname, '../renderer') })
    setUiLang(normalizeLang(process.env.GENOFFICE_LANG ?? app.getLocale()))
    // packaged builds get the Dock icon from icon.icns; dev shows Electron's default
    if (isDev && process.platform === 'darwin') {
      app.dock?.setIcon(join(app.getAppPath(), 'build/icon.png'))
    }
    buildDocsMenu()
    createDocsWindow()
    initDocsAutoUpdater(() => mainWindow)
    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createDocsWindow()
    })
  })

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit()
  })
}
