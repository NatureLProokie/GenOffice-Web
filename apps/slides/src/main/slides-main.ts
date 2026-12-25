/** Electron window, menu and native capabilities for the shared Slides runtime. */
import { BackendCore } from '@genoffice/backend-core/core'
import { registerSlidesServices,type SlidesHostOptions } from '@genoffice/backend-core/slides-services'
import { registerProjectService } from '@genoffice/backend-core/project-service'
import { createLibraryStore } from '@genoffice/backend-core/library'
import {slidesRecentStore} from '@genoffice/backend-core/editor-recent-service'
import { uniquePathIn } from '@genoffice/backend-core/file-name'
import { attachElectronBackend } from '@genoffice/backend-adapter-electron'
import type { CreateDocumentRequest } from '../shared/create-document'
import { slidesClipboard } from './slides-clipboard'
import { registerAiIpc,slidesAiTemplateMessages } from './ai-ipc'
import { slidesFontStoreEnv } from './font-store'
import {
  clipboard,
  app,
  BrowserWindow,
  desktopCapturer,
  dialog,
  ipcMain,
  Menu,
  nativeImage,
  session as electronSession,
  shell,
  systemPreferences,
  webContents,
  WebContentsView,
} from 'electron'
import type { WebContents } from 'electron'
import { execFile } from 'node:child_process'
import { writeFile,rm } from 'node:fs/promises'
import { existsSync } from 'node:fs'
import { basename, join, resolve } from 'node:path'
import { HiddenPdfTargets } from '@genoffice/electron-utils/headless-mode'
import { cleanupExpiredGeneratedPages } from './generated-page-temp'
import { isSlidesScreenRecordingSource } from './display-media-gate'
import { printSlidesHtml } from './print-window'
import { loadPrintHtml } from '@genoffice/electron-utils/print-window'
import { printOutcome,printJobOptions } from '@genoffice/electron-utils/print-job'
import { printPdfViaCups,printToPdfOptionsFor } from '@genoffice/electron-utils/print-cups'
import { queryPrinterOptions,DRIVER_OPTION_NAMES } from '@genoffice/electron-utils/printer-options'
import { setGskProxyUrl } from '@genoffice/ai-search'
import {
  appMenuLabels,
  appMenuTemplate,
  configuredDefaultSaveDir,
  contextMenuLabels,installContextMenu,
  installNavigationGuard,
  isHeadlessMode,
  safeExternalUrl,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  helpMenuTemplate,
  toggleDevToolsItem,
  settingsMenuItem,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
  configuredAuthorName,
  sharedPathGrants,
  captureScreenSource,
  listScreenSources
} from '@genoffice/electron-utils'
import { createMainProcessProxyDispatcher } from '@genoffice/electron-utils/main-proxy'

import { getUiLang,normalizeLang,setUiLang } from '@genoffice/i18n'
import {listEmbeddedFonts,type OpenedPptx} from '@genoffice/pptx-engine'
import {imageDpiFromBytes} from '@genoffice/pptx-render'

import { shapedMetricsReady } from './shaped-metrics'
import { OPENABLE_DECK_EXTENSIONS } from '../shared/deck-open-formats'
import type {
  NativeClipboardOp,PrintSlidesOp,ApplyTxnOp,
  ApplyTxnResult
} from '../shared/ipc'
import { buildPrintDocumentHtml,printPageSizeIn } from '../shared/print-html'

import { tm } from './i18n-main'
import { isMenuStringKey,tMenu } from './i18n/strings-menu'
import {
  applyMenuChecks,
  applyMenuEnabled,
  clickedByAccelerator,
  isMenuItemDisabled,
  menuItemId,
  restoreMenuCheck,
} from './menu-checks'
import {
  COMMANDS,
  acceleratorFor,
  toCommandMenuState,
  type CommandDef,
  type CommandId,
  type CommandMenuState,
} from '../shared/commands'
import { MENU_LAYOUT,type MenuNode,type MenuSlot,type MenuTop } from '../shared/menu-layout'
import {
  attachedIds,
  editorAttachedIds,dialogParent,getFontMetrics,
  hostWindowFor,
  resetFontMetrics,
  makeMediaResolver, readSlideMedia,
  runtime,
  scheduleDeckBroadcast,
  scheduleHistoryNotify,
  sessionDirty,
  setActiveSlidesWebContents,
  sessions,
  showChrome,windowRefs,
  type Session
} from './session-state'
import { registerEmbeddedFonts } from './fonts'
import { listMetafileFonts } from './metafile-fonts'
import {
  initFontStore
} from './font-store'

import { audiencePresenterId,registerPresenterIpc } from './presenter-show'
export {
  configureSlidesRuntime,
  setActiveSlidesWebContents,
  setSlidesShellWindow,
  setSlidesHostWindowHook,
  setSlidesShowBleed,
} from './session-state'
export { registerAiIpc } from './ai-ipc'

/** standalone: path queued before window creation (argv/open-file) */
let pendingOpenPath: string | null = null
/** tab mode: each view queues its own path; the renderer consumes it after mounting */
const pendingByWc = new Map<number, string>()

/** Consume a queued path for the shared backend-core Slides session. */
export function consumeSlidesPendingPath(senderId: number): string | null {
  vibFlip.get(senderId)?.('#00000000')
  const queued = pendingByWc.get(senderId) ?? pendingOpenPath
  if (!queued) return null
  if (pendingByWc.get(senderId) === queued) pendingByWc.delete(senderId)
  if (pendingOpenPath === queued) pendingOpenPath = null
  if (!existsSync(queued)) return null
  sharedPathGrants().grant(senderId, [queued])
  return queued
}
/**
 * Renderer freeze watchdog: the freeze is sporadic and has never
 * reproduced under instrumentation, so when it does happen, capture the
 * discriminating evidence (per-process CPU/RSS, GPU feature state, and on
 * macOS native thread stacks of the renderer/GPU processes) and give
 * the user a way out. Reload restores from the main-side session, and the
 * 30s recovery draft bounds the loss for a force-quit instead.
 */
const freezeDialogOpen = new Set<number>()

async function handleRendererFreeze(wc: WebContents): Promise<void> {
  const ts = Date.now()
  try {
    const appMetrics = app.getAppMetrics()
    const diagnostics = {
      at: new Date().toISOString(),
      webContentsId: wc.id,
      sessionPath: sessions.get(wc.id)?.path ?? null,
      dirty: slidesIsDirty(wc.id),
      appMetrics,
      gpuFeatureStatus: app.getGPUFeatureStatus(),
    }
    await writeFile(
      join(app.getPath('userData'), `freeze-diagnostics-${ts}.json`),
      JSON.stringify(diagnostics, null, 2),
    )
    // macOS: native thread stacks of the renderer + GPU processes, taken from
    // outside the frozen event loop (task_for_pid based, so it works even when
    // a CDP attach suppresses the hang monitor and Runtime.evaluate is stuck).
    // This is the discriminating evidence for the freeze: a renderer main thread
    // parked in gpu::CommandBufferProxyImpl::WaitFor* confirms the GPU
    // command-buffer-wait hypothesis. Best effort — `sample` is denied for
    // hardened-runtime builds without the get-task-allow entitlement.
    if (process.platform === 'darwin') {
      const gpuPid = appMetrics.find((m) => m.type === 'GPU')?.pid
      const targets: Array<[string, number | undefined]> = [
        ['renderer', wc.getOSProcessId()],
        ['gpu', gpuPid],
      ]
      for (const [label, pid] of targets) {
        if (!pid) continue
        const out = join(app.getPath('userData'), `freeze-stacks-${ts}-${label}-${pid}.txt`)
        // Fire and forget: sampling runs for ~3s and must not delay the dialog
        execFile('/usr/bin/sample', [String(pid), '3', '-file', out], () => {})
      }
    }
  } catch {
    /* diagnostics must never make the freeze worse */
  }
  if (freezeDialogOpen.has(wc.id)) return
  freezeDialogOpen.add(wc.id)
  try {
    const parent = hostWindowFor(wc)
    const options = {
      type: 'warning' as const,
      message: tm('freezeTitle'),
      detail: tm('freezeBody'),
      buttons: [tm('freezeWait'), tm('freezeReload')],
      defaultId: 0,
      cancelId: 0,
    }
    const { response } = parent
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
    if (response === 1 && !wc.isDestroyed()) {
      wc.forcefullyCrashRenderer()
      wc.reload()
    }
  } finally {
    freezeDialogOpen.delete(wc.id)
  }
}

function trackSlidesWebContents(wc: WebContents): void {
  windowRefs.activeWebContents = wc
  wc.on('unresponsive', () => void handleRendererFreeze(wc))
  // The AI panel opens links via window.open; route them to the system
  // browser instead of spawning an in-app window with remote content.
  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url)
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  wc.once('destroyed', () => {
    // Untitled recovery draft: cleaned up on a clean close, kept when the session died dirty
    const s = sessions.get(wc.id)
    if (s && !s.path && !sessionDirty(s)) void slidesRuntime?.recovery.discard(s)
    sessions.delete(wc.id)
    pendingByWc.delete(wc.id)
    closeSaveWaiters.get(wc.id)?.(false)
    closeSaveWaiters.delete(wc.id)
    autoSavePrefByWc.delete(wc.id)
    if (windowRefs.activeWebContents === wc) windowRefs.activeWebContents = null
  })
}
/** Shell hook: the deck's file took a new name or folder; everything keyed on the path follows */
let slidesFileMovedHook: ((oldPath: string, newPath: string) => void) | null = null
export function setSlidesFileMovedHook(
  fn: ((oldPath: string, newPath: string) => void) | null,
): void {
  slidesFileMovedHook = fn
}

/** Shell hook: a view opened a file (including ⌘O inside a tab) — used to update tab titles and de-duplicate paths */
let slidesOpenedHook: ((wc: WebContents, path: string) => string | void) | null = null
export function setSlidesOpenedHook(
  fn: ((wc: WebContents, path: string) => string | void) | null,
): void {
  slidesOpenedHook = fn
}

export function notifySlidesOpened(wcId: number, path: string): string {
  const wc = webContents.fromId(wcId)
  if (!wc || wc.isDestroyed()) return path
  const moved = slidesOpenedHook?.(wc, path)
  return typeof moved === 'string' && moved ? moved : path
}

/** Detached editor windows (createSlidesWindow), keyed by webContents id — their titles are owned here */
const standaloneWindows = new Map<number, BrowserWindow>()

/**
 * A shared session's path changed (Save As): sync every attached surface — the
 * shell tab title/path of tab-hosted windows (via the opened hook; a no-op for
 * non-tab webContents) and the window title of detached editors. Without this a
 * Save As from a detached window left the shell tab on the old path, breaking
 * open-by-path dedupe.
 */
function syncAttachedPaths(session: Session, path: string): void {
  for (const id of attachedIds(session)) {
    const wc = webContents.fromId(id)
    if (!wc || wc.isDestroyed()) continue
    slidesOpenedHook?.(wc, path)
    // Peer renderers keep the path in React state (Save As defaults, path-keyed
    // guides); the saver also gets it from its own IPC result — idempotent
    wc.send('slides:renamed', path)
    const win = standaloneWindows.get(id)
    if (win && !win.isDestroyed()) win.setTitle(basename(path))
  }
}

/** Automation uses the same session and callbacks as a renderer in this tab. */
export function applySessionTxn(senderId:number,req:ApplyTxnOp):ApplyTxnResult|null {
  return slidesRuntime?.applyTransaction({transport:'electron',senderId,emit:(event,...args)=>webContents.fromId(senderId)?.send(event,...args)},req)??null
}
export async function saveSessionDeckTo(senderId:number,filePath:string,overwrite:boolean){
  if(!slidesRuntime)throw new Error('Slides service is not ready.')
  return slidesRuntime.saveForAutomation({transport:'electron',senderId},filePath,overwrite)
}
const OPEN_RECENT_MENU_ID = 'slides:open-recent-menu'
const APP_SETTINGS_PATH = () => join(app.getPath('userData'), 'app-settings.json')

/** Settings → General author name, falling back to the OS account */
function commentAuthorName(): string {
  return configuredAuthorName(app)
}

const slidesRecent=()=>slidesRecentStore(app.getPath('userData'))
export function readSlidesRecentFiles(): string[] {return slidesRecent().paths()}
export async function replaceSlidesRecentFile(oldPath:string,newPath:string):Promise<void>{
  slidesRecent().replace(oldPath,newPath)
}
function refreshRecentMenu(){
  if (Menu.getApplicationMenu()?.getMenuItemById(OPEN_RECENT_MENU_ID)) installSlidesMenu()
}

/** Shell notification: an open view's file was renamed — sync the session path (subsequent
 *  saves write the new file) and push to the renderer to update the editor title bar. */
export function slidesFileRenamed(wc: WebContents, oldPath: string, newPath: string): void {
  const session = sessions.get(wc.id)
  if (session && session.path === oldPath) {
    session.path = newPath
    void slidesRuntime?.recovery.moved(session, oldPath, newPath)
  }
  wc.send('slides:renamed', newPath)
}


export async function notifySlidesFileMoved(
  senderId: number | undefined,
  oldPath: string,
  newPath: string,
): Promise<void> {
  const session = typeof senderId === 'number' ? sessions.get(senderId) : undefined

  if (slidesFileMovedHook) slidesFileMovedHook(oldPath, newPath)
  else await replaceSlidesRecentFile(oldPath, newPath)
  if (session) {
    session.path = newPath
    syncAttachedPaths(session, newPath)
  }
}

/** Keep titles of peer windows in sync with the path chosen by the core. */
function completeSlidesBackendSave(wcId: number, path: string, previousPath?: string | null): void {
  const session = sessions.get(wcId)
  if (session && previousPath !== path) syncAttachedPaths(session, path)
}

// ── Close guard (aligned with sheets/pdf): dirty sessions prompt Save/Don't Save/Cancel before closing a tab/window ──
const closeSaveWaiters = new Map<number, (ok: boolean) => void>()
/** Autosave toggle mirrored from the renderer: files with it on save silently on close and proceed, no dialog */
const autoSavePrefByWc = new Map<number, boolean>()

ipcMain.on('slides:autosave-pref', (event, on: unknown) => {
  autoSavePrefByWc.set(event.sender.id, on === true)
})

ipcMain.on('slides:close-save-result', (event, ok: unknown) => {
  const waiter = closeSaveWaiters.get(event.sender.id)
  if (!waiter) return
  closeSaveWaiters.delete(event.sender.id)
  waiter(ok === true)
})

/** Ask the renderer to run the full save flow and await the result (failure/timeout = false). */
function requestRendererSave(contents: WebContents): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeSaveWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    closeSaveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send('slides:close-save-request')
  })
}

export function slidesIsDirty(webContentsId: number): boolean {
  const session = sessions.get(webContentsId)
  return !!session && sessionDirty(session)
}

/**
 * Close guard for the slides renderer: true means proceed with closing.
 * Clean -> true; with changes -> Save/Don't Save/Cancel. Choosing Save asks the renderer to run
 * the existing save flow (flushNotes + adoptSavedSlides + Save As dialog for untitled) and
 * awaits the result; on failure/timeout stay open.
 */
export async function requestSlidesClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!slidesIsDirty(contents.id) || contents.isDestroyed()) return true
  // A shared session stays alive in another EDITOR window; this window can leave
  // without a save prompt — the changes are not being discarded. View-only
  // attachments (presenter audience) don't count: they cannot save.
  const shared = sessions.get(contents.id)
  if (shared && editorAttachedIds(shared).length > 1) return true
  // Autosave on and a path exists: save silently and proceed without bothering the user; only a failed save falls through to the dialog
  if (autoSavePrefByWc.get(contents.id) && sessions.get(contents.id)?.path) {
    if (await requestRendererSave(contents)) return true
  }
  const options = {
    type: 'warning' as const,
    message: tm('closeUnsavedMsg'),
    detail: tm('closeUnsavedDetail'),
    buttons: [tm('menuSave'), tm('btnDontSave'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  }
  const { response } =
    parent && !parent.isDestroyed()
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
  if (response === 2) return false
  if (response === 1) {
    // User explicitly discarded changes: also delete the recovery copy, so the next open does not show a pointless recovery prompt
    const session = sessions.get(contents.id)
    if (session) await slidesRuntime?.recovery.discard(session)
    return true
  }
  return requestRendererSave(contents)
}

/**
 * Drop a session's crash-recovery copies without saving — the dialog-free
 * counterpart of answering "Don't Save" in `requestSlidesClose`, for the MCP
 * `open_documents` discard path (which must not raise a prompt the user did not
 * start). Without this the autosave copy survives, and the next open offers to
 * restore edits the caller explicitly discarded.
 */
export function discardSlidesRecovery(contents: WebContents): void {
  const session = sessions.get(contents.id)
  if (session) void slidesRuntime?.recovery.discard(session)
}



/** Register the deck's usable embedded fonts before layout; new faces invalidate cached metrics. */
function adoptEmbeddedFonts(opened: OpenedPptx): void {
  try {
    if (registerEmbeddedFonts(listEmbeddedFonts(opened.archive))) resetFontMetrics()
  } catch {
    // Embedded fonts are best-effort: a malformed fntdata must never block opening
  }
  // Metafile pictures draw text through canvas fonts: resolving their facenames here puts the
  // Office-private faces (Yu Gothic UI, MS PGothic…) on the renderer's private-font list before
  // the EMF/WMF previews rasterize.
  try {
    const metrics = getFontMetrics()
    for (const f of listMetafileFonts(opened.archive))
      metrics.displayFamily?.({
        fontFamily: f.family,
        fontSizePx: 100,
        bold: f.bold,
        italic: f.italic,
      })
  } catch {
    // best-effort as well
  }
}

async function openAndBuild(wc: WebContents, path: string, fitWidthPx: number) {
  sharedPathGrants().grant(wc.id, [path])
  const controller = new AbortController()
  wc.once('destroyed', () => controller.abort())
  return slidesBackend?.invoke('slides:open-path', [path, fitWidthPx], {
    transport: 'electron', senderId: wc.id, signal: controller.signal, dialog: slidesDialog(wc),
  })
}

/** Directory where AI-generated drafts are saved: the configurable default save folder (falls back to <Documents>/GenOffice) */
function getDraftsDir(): string {
  return configuredDefaultSaveDir(app)
}

/** After a successful Slides → PDF export: open the file in a PDF tab (shell)
 * or reveal it in the folder (standalone). Tab-opening failure must not
 * report the export itself as failed — the file is already persisted. */
export function openExportedPdf(path: string): void {
  // Headless export must stay silent: no tab, no Finder window.
  if (isHeadlessMode()) return
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    console.warn('[slides] Failed to open exported PDF:', err)
  }
  shell.showItemInFolder(path)
}

let ipcRegistered = false

let slidesBackend: BackendCore | undefined

let slidesRuntime: ReturnType<typeof registerSlidesServices> | undefined

export function configureSlidesBackend(core: BackendCore, services: ReturnType<typeof registerSlidesServices>): void {
  slidesBackend = core
  slidesRuntime = services
}

function sharedBackendSession(value: unknown): Session | null {
  if (value === null || typeof value !== 'object') return null
  const candidate = value as Partial<Session>
  if (
    typeof candidate.path !== 'string' ||
    !candidate.opened ||
    typeof candidate.fitWidthPx !== 'number' ||
    !Array.isArray(candidate.undoStack) ||
    !Array.isArray(candidate.redoStack)
  ) {
    return null
  }
  candidate.dirty ??= false
  candidate.metaDirty ??= false
  return candidate as Session
}

export function getSlidesBackendSession(senderId: number): Session | undefined {
  const session = sessions.get(senderId)
  if (session) session.resolveMedia = makeMediaResolver
  return session
}

export function slidesBackendSessions(): Iterable<Session> {
  return sessions.values()
}

export { audiencePresenterId as slidesAudiencePresenterId } from './presenter-show'

export async function prepareLinkedSlidesBackendSession(value: {
  opened: OpenedPptx
}): Promise<void> {
  await shapedMetricsReady()
  adoptEmbeddedFonts(value.opened)
}

export function adoptSlidesBackendSession(senderId: number, value: unknown): void {
  const session = sharedBackendSession(value)
  if (!session) return
  session.resolveMedia = makeMediaResolver
  sessions.set(senderId, session)
  scheduleHistoryNotify(session)
}

export function notifySlidesBackendSessionChanged(value: unknown): void {
  const session = sharedBackendSession(value)
  if (session) scheduleDeckBroadcast(session)
}

export function notifySlidesBackendHistoryChanged(value: unknown): void {
  const session = sharedBackendSession(value)
  if (session) scheduleHistoryNotify(session)
}

/** Native callbacks for both the standalone app and Shell's Slides views. */
export function slidesElectronHost(defaultSaveDir: () => string): SlidesHostOptions {
  return {
    slidesMediaLoginError: () => tm('errGskCli'),
    slidesAiMessages: slidesAiTemplateMessages,
    slidesFontStore: slidesFontStoreEnv,
    slidesFontMetrics: getFontMetrics,
    slidesImageThumbnail: async (bytes, maxEdge) => {
      try {
        const image = nativeImage.createFromBuffer(Buffer.from(bytes))
        const { width, height } = image.getSize()
        if (!width || !height) return null
        const scale = Math.min(1, maxEdge / Math.max(width, height))
        const thumbnail = image.resize({
          width: Math.max(1, Math.round(width * scale)),
          height: Math.max(1, Math.round(height * scale)),
          quality: 'good',
        })
        return { base64: thumbnail.toJPEG(75).toString('base64'), mime: 'image/jpeg' }
      } catch {
        return null
      }
    },
    slidesPdfWindow: () =>
      new BrowserWindow({
        show: false,
        webPreferences: { sandbox: true, backgroundThrottling: false },
      }),
    canExportSlidesPdfPath: (context, path) => context.transport === 'electron' &&
      typeof context.senderId === 'number' && headlessExportTargets.allows(context.senderId, path),
    onSlidesPdfExported: async (context, path) => {
      if (context.transport !== 'electron') await context.openFile?.(path)
      else if (typeof context.senderId === 'number' && !headlessExportTargets.has(context.senderId)) openExportedPdf(path)
    },
    onSlidesFontsChanged: () => {
      for (const session of slidesBackendSessions()) notifySlidesBackendSessionChanged(session)
    },
    onSlidesFileOpened: (context, path) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? notifySlidesOpened(context.senderId, path)
        : undefined,
    canOpenSlidesPath: (senderId, path) =>
      process.env.GENOFFICE_E2E === '1' || sharedPathGrants().has(senderId, path),

    pickSlidesOpenPath: async (context) => {
      if (context.transport !== 'electron' || typeof context.senderId !== 'number') {
        const selection = await context.dialog?.showOpenDialog({
          title: getUiLang() === 'zh' ? '打开演示文稿' : 'Open presentation',
          properties: ['openFile'],
          filters: [{ name: 'PowerPoint', extensions: [...OPENABLE_DECK_EXTENSIONS] }],
        })
        return selection && !selection.canceled ? (selection.filePaths[0] ?? null) : null
      }
      const owner = webContents.fromId(context.senderId)
      if (!owner || owner.isDestroyed()) return null
      const selection = await showOpenDialogWithMemory(
        dialog,
        BrowserWindow.fromWebContents(owner) ?? undefined,
        {
          properties: ['openFile'],
          filters: [{ name: 'PowerPoint', extensions: [...OPENABLE_DECK_EXTENSIONS] }],
        },
      )
      if (selection.canceled || !selection.filePaths[0]) return null
      sharedPathGrants().grant(context.senderId, [selection.filePaths[0]])
      return selection.filePaths[0]
    },

    slidesSaveAsPath: async (context, defaultPath) => {
      if (context.transport !== 'electron') {
        const result = await context.dialog?.showSaveDialog({
          defaultPath,
          filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
        })
        return !result || result.canceled ? null : (result.filePath ?? null)
      }
      const contents =
        typeof context.senderId === 'number' ? webContents.fromId(context.senderId) : undefined
      const parent =
        contents && !contents.isDestroyed()
          ? BrowserWindow.fromWebContents(contents)
          : BrowserWindow.getFocusedWindow()
      const result = await showSaveDialogWithMemory(
        dialog,
        parent,
        {
          defaultPath,
          filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
        },
        defaultSaveDir(),
      )
      return result.canceled ? null : (result.filePath ?? null)
    },
    onSlidesSaved: (context, path, previousPath) => {
      if (context.transport === 'electron' && typeof context.senderId === 'number') {
        completeSlidesBackendSave(context.senderId, path, previousPath)
        refreshRecentMenu()
      }
    },
    getSlidesSession: (context) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? (getSlidesBackendSession(context.senderId) ?? null)
        : undefined,
    canEditSlides: (context) =>
      context.transport !== 'electron' ||
      typeof context.senderId !== 'number' ||
      getSlidesBackendSession(context.senderId)?.readOnly !== true,
    canReadSlidesMediaPath: (senderId, path) => sharedPathGrants().has(senderId, path),
    slidesObjectPreview: (bytes, ext) => runtime.renderObjectPreview?.(bytes, ext) ?? Promise.resolve(null),
    slidesOpenSessions: slidesBackendSessions,
    slidesPresenterId: audiencePresenterId,
    prepareLinkedSlidesSession: prepareLinkedSlidesBackendSession,
    slidesLinkedLabels: () => ({
      save: tm('menuSave'),
      discard: tm('btnDontSave'),
      cancel: tm('btnCancel'),
      saveMessage: (path) => tm('linkedSaveMsg', { path }),
    }),
    slidesObjectLabels: () => ({
      title: tm('dlgInsertObject'),
      officeFiles: tm('filterOfficeFiles'),
      allFiles: tm('filterAll'),
    }),
    slidesImageToPng: async (bytes) => {
      const image = nativeImage.createFromBuffer(Buffer.from(bytes))
      return image.isEmpty() ? null : new Uint8Array(image.toPNG())
    },
    slidesImageCodec: () => ({
      size: (bytes) => {
        const image = nativeImage.createFromBuffer(Buffer.from(bytes))
        return image.isEmpty() ? null : image.getSize()
      },
      dpi: imageDpiFromBytes,
      opaque: (bytes) => {
        const bgra = nativeImage.createFromBuffer(Buffer.from(bytes)).toBitmap()
        for (let i = 3; i < bgra.length; i += 4) if (bgra[i] !== 255) return false
        return bgra.length > 0
      },
      render: (bytes, plan, quality) => {
        let image = nativeImage.createFromBuffer(Buffer.from(bytes))
        if (plan.crop) image = image.crop(plan.crop)
        image = image.resize({ ...plan.size, quality: 'best' })
        return new Uint8Array(quality === null ? image.toPNG() : image.toJPEG(quality))
      },
    }),
    canReadSlidesAttachmentPath: (senderId, path) => sharedPathGrants().has(senderId, path),
    onSlidesSessionOpened: (context, session) => {
      if (context.transport === 'electron' && typeof context.senderId === 'number') {
        adoptSlidesBackendSession(context.senderId, session)
      }
    },
    onSlidesSessionChanged: (context, session) => {
      if (context.transport === 'electron' && typeof context.senderId === 'number') {
        notifySlidesBackendSessionChanged(session)
      }
    },
    onSlidesHistoryChanged: (context, session) => {
      if (context.transport === 'electron' && typeof context.senderId === 'number') {
        notifySlidesBackendHistoryChanged(session)
      }
    },
    onSlidesFileMoved: (context, _session, oldPath, newPath) =>
      notifySlidesFileMoved(context.senderId, oldPath, newPath),
    slidesClipboardProbe: () =>
      clipboard.availableFormats().some((format) => format.startsWith('image/')) ||
      clipboard.readText().trim().length > 0,
    slidesChartSchemeLabels: () => ({
      themeDefault: tm('schemeThemeDefault'),
      colorful: tm('schemeColorful'),
      colorful2: tm('schemeColorful2'),
      mono: (index) => tm('schemeMono', { n: index }),
    }),
    consumeSlidesHeadlessExport,
    consumeSlidesPendingPath,
  }
}

function slidesDialog(contents?: WebContents): NonNullable<import('@genoffice/api-contract').ApiContext['dialog']> {
  const parent = () => {
    if (!contents) return undefined
    if (typeof contents.isDestroyed === 'function' && contents.isDestroyed()) return undefined
    return hostWindowFor(contents)
  }
  return {
    showOpenDialog: (options) => showOpenDialogWithMemory(dialog, parent(), options as Electron.OpenDialogOptions),
    showSaveDialog: (options) => showSaveDialogWithMemory(dialog, parent() ?? null, options as Electron.SaveDialogOptions, getDraftsDir()),
    showMessageBox: async (options) => {
      const settings = options as Electron.MessageBoxOptions
      const owner = parent()
      return owner ? dialog.showMessageBox(owner, settings) : dialog.showMessageBox(settings)
    },
  }
}

function attachStandaloneSlides(): void {
  const core = new BackendCore()
  const userDataDir = app.getPath('userData')
  const library = createLibraryStore({
    recentPath: join(userDataDir,'recent.json'),
    settingsPath: APP_SETTINGS_PATH(),
    starredPath: join(userDataDir, 'starred.json'),
  })
  const services = registerSlidesServices(core, {
    ...slidesElectronHost(getDraftsDir),
    library,
    userDataDir,
    defaultSaveDir: getDraftsDir,
    authorName: commentAuthorName,
    uniquePath: uniquePathIn,
    createDocument: runtime.createDocument
      ? (request) => runtime.createDocument!(request as CreateDocumentRequest)
      : undefined,
  })
  configureSlidesBackend(core, services)
  // A few renderer-facing tests provide a minimal Electron app mock without
  // EventEmitter methods. The real Electron app always has `once`; keeping the
  // lifecycle hook optional preserves those adapter-level tests while still
  // closing the shared service during desktop shutdown.
  if (typeof app.once === 'function') app.once('before-quit', () => void services.close())
  core.register('app:get-language', () => getUiLang())
  attachElectronBackend({
    core,
    ipcMain,
    contextForEvent: ({ sender }) => {
      const contents = sender?.id === undefined ? null : webContents.fromId(sender.id)
      return {
        openFile: async (path) => (await shell.openPath(path)) === '',
        openExternal: (url) => shell.openExternal(url),
        clipboard: slidesClipboard,
        dialog: slidesDialog(contents ?? undefined),
      }
    },
  })
}

export function registerSlidesIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  // AI-generated slide pages land in app-owned temp directories; sweep
  // expired ones at startup (never at land time — markers can be redeemed
  // more than once), mirroring the sheets pasted-file cleanup.
  void cleanupExpiredGeneratedPages(app.getPath('temp'))

  initFontStore()
  if (!slidesBackend) {
    attachStandaloneSlides()
  }

  // Screen recording: source dispatch for the renderer's navigator.mediaDevices.getDisplayMedia.
  // macOS prefers the system picker (with its permission flow), falling back to the first screen.
  void app.whenReady().then(() => {
    electronSession.defaultSession.protocol.handle('genoffice-slide-media', (request) => {
      const media = readSlideMedia(request.url)
      if (!media) return new Response(null, { status: 404 })
      return new Response(media.body as BodyInit, {
        headers: {
          'Content-Type': media.mime,
          'Content-Length': String(media.body.byteLength),
          'Access-Control-Allow-Origin': '*',
          'Cache-Control': 'no-store',
        },
      })
    })
    try {
      electronSession.defaultSession.setDisplayMediaRequestHandler(
        (request, callback) => {
          // The handler rides the shared default session, so every app's
          // frames reach it; only the Slides renderer may record a screen.
          // On Windows/Linux a grant here is silent (no system picker), and
          // a hostile document one click away in the HTML preview otherwise
          // gets the user's screen — see display-media-gate.ts.
          if (!isSlidesScreenRecordingSource(request.frame?.url, runtime.rendererDevUrl)) {
            callback({})
            return
          }
          desktopCapturer
            .getSources({ types: ['screen', 'window'] })
            .then((sources) => {
              if (sources[0]) callback({ video: sources[0] })
              else callback({})
            })
            .catch(() => callback({}))
        },
        { useSystemPicker: true },
      )
    } catch {
      /* Older Electron lacks this API: the screen-record button will get no stream and report failure */
    }
  })

  ipcMain.handle('slides:screen-sources', (e) =>
    listScreenSources(hostWindowFor(e.sender)?.getMediaSourceId()),
  )

  ipcMain.handle(
    'slides:capture-screen-source',
    async (e, op: { id: string; hideWindow?: boolean }) => {
      const win = op.hideWindow ? hostWindowFor(e.sender) : undefined
      if (!win) return captureScreenSource(op.id)
      // Screen Clipping shows what is behind this window, as PowerPoint steps aside for it
      win.hide()
      try {
        await new Promise((done) => setTimeout(done, 350))
        return await captureScreenSource(op.id)
      } finally {
        win.show()
      }
    },
  )

  ipcMain.handle('slides:microphone-access', async () => {
    if (process.platform !== 'darwin') return true
    if (systemPreferences.getMediaAccessStatus('microphone') === 'granted') return true
    return systemPreferences.askForMediaAccess('microphone')
  })

  // System clipboard while text-editing (menu commands are echoed back by the renderer per context)
  ipcMain.handle('slides:native-clipboard', (e, op: NativeClipboardOp) => {
    if (op === 'cut') e.sender.cut()
    else if (op === 'copy') e.sender.copy()
    else if (op === 'pasteAndMatchStyle') e.sender.pasteAndMatchStyle()
    else e.sender.paste()
  })

  ipcMain.handle('slides:show-character-viewer', () => {
    // a system panel cannot be driven by the e2e suite: it keeps the in-app dialog
    if (process.env.GENOFFICE_E2E === '1') return false
    if (process.platform !== 'darwin' || !app.isEmojiPanelSupported()) return false
    app.showEmojiPanel()
    return true
  })

  // The driver option groups one queue advertises, for the print dialog's
  // dropdowns (same surface the PDF dialog exposes; genoffice#2347's chain).
  ipcMain.handle('slides:printer-options', async (_e, queue: unknown) => {
    if (typeof queue !== 'string' || !/^[A-Za-z0-9_.+-]{1,128}$/.test(queue)) return []
    const groups = await queryPrinterOptions(queue)
    return groups.filter((g) => DRIVER_OPTION_NAMES.includes(g.name))
  })

  ipcMain.handle('slides:printers', async (e) => {
    const printers = await e.sender.getPrintersAsync()
    return printers.map((p) => ({ name: p.name, displayName: p.displayName || p.name }))
  })

  ipcMain.handle(
    'slides:print',
    async (e, op: PrintSlidesOp): Promise<{ ok: boolean; error?: string }> => {
      // Page assembly is shared with the renderer's print-preview pane (print-html.ts)
      const html = buildPrintDocumentHtml({
        srcs: op.pngsBase64.map((b64) => `data:image/png;base64,${b64}`),
        ratio: op.widthPx / op.heightPx,
        layout: op.layout ?? 'full',
        ...(op.notes ? { notes: op.notes } : {}),
        ...(op.notesMaths ? { notesMaths: op.notesMaths } : {}),
        ...(op.notesFrames ? { notesFrames: op.notesFrames } : {}),
        ...(op.notesTexts ? { notesTexts: op.notesTexts } : {}),
        ...(op.handoutTexts ? { handoutTexts: op.handoutTexts } : {}),
        ...(op.orientation ? { orientation: op.orientation } : {}),
        ...(op.frame ? { frame: true } : {}),
        ...(op.numbers ? { numbers: op.numbers } : {}),
        ...(op.outline ? { outline: op.outline } : {}),
      })
      const owner = hostWindowFor(e.sender) ?? dialogParent()
      const buildWindow = (visibleDialog: boolean) =>
        new BrowserWindow({
          show: false,
          ...(owner && !owner.isDestroyed() ? { parent: owner } : {}),
          // Windows attaches the native dialog to the printed window: only the
          // system-dialog route needs it visible and sized
          ...(process.platform === 'win32' && visibleDialog
            ? {
                width: 900,
                height: 700,
                autoHideMenuBar: true,
                closable: false,
                skipTaskbar: true,
              }
            : {}),
          webPreferences: { sandbox: true },
        })
      const opts = printJobOptions(op.job)
      if (opts.silent) {
        const win = buildWindow(false)
        let tempDir: string | null = null
        try {
          tempDir = (await loadPrintHtml(win, html, 'slides.html', 'genoffice-slides-print-'))
            .tempDir
          if (process.platform === 'darwin') {
            // Chromium's silent print can drop a job outright on macOS — no
            // queue entry, no callback error (genoffice#2347). Bake the sheets
            // at the layout's own paper and spool through lp instead.
            const size = printPageSizeIn(
              op.layout ?? 'full',
              op.orientation,
              op.widthPx / op.heightPx,
            )
            const printed = await win.webContents.printToPDF(
              printToPdfOptionsFor({
                marginsIn: { top: 0, bottom: 0, left: 0, right: 0 },
                widthIn: size.width,
                heightIn: size.height,
              }),
            )
            return printPdfViaCups(printed, opts)
          }
          const result = await new Promise<{ success: boolean; failureReason: string }>(
            (resolve) => {
              win.webContents.print({ ...opts, printBackground: true }, (success, failureReason) =>
                resolve({ success, failureReason }),
              )
            },
          )
          return printOutcome(result.success, result.failureReason, true)
        } catch (err) {
          return { ok: false, error: err instanceof Error ? err.message : String(err) }
        } finally {
          if (tempDir) await rm(tempDir, { recursive: true, force: true })
          if (!win.isDestroyed()) win.destroy()
        }
      }
      const win = buildWindow(true)
      return printSlidesHtml(html, win)
    },
  )

  ipcMain.on('slides:headless-export-done', (e, result: unknown) => {
    const settle = headlessExportWaiters.get(e.sender.id)
    if (!settle) return
    headlessExportWaiters.delete(e.sender.id)
    const state = result as { ok?: unknown; error?: unknown } | null
    settle({
      ok: state?.ok === true,
      ...(typeof state?.error === 'string' ? { error: state.error } : {}),
    })
  })

  // ── Show fullscreen: macOS native fullscreen is an animated Space transition, so
  // the slideshow would render windowed for ~1s mid-flight. Instead one call covers
  // everything while the show's black root hides the relayout: the tab view bleeds
  // over the tab strip (shell hook) and the window snaps via simpleFullScreen (same
  // trick as the audience window in presenter-show.ts). The renderer skips HTML
  // fullscreen on macOS entirely. Snap is skipped when the user already fullscreened
  // the window into its own Space; Windows/Linux keep HTML fullscreen (instant there)
  // and only need the bleed. Release is debounced: React strict-mode remounts and
  // presenter→show handoffs flip off→on within a tick, and honoring the off
  // immediately makes the window visibly bounce. ──
  let showFsRelease: ReturnType<typeof setTimeout> | null = null
  ipcMain.handle('slides:show-fullscreen', (e, on: boolean) => {
    // a detached editor window fullscreens itself, never the shell behind it
    const win = hostWindowFor(e.sender)
    if (!win || win.isDestroyed()) return
    const wc = e.sender
    if (showFsRelease) {
      clearTimeout(showFsRelease)
      showFsRelease = null
    }
    if (on) {
      showChrome.setBleed?.(wc, true)
      if (process.platform === 'darwin' && !win.isFullScreen()) {
        win.setFullScreenable(false)
        if (!win.isSimpleFullScreen()) win.setSimpleFullScreen(true)
      }
      // The snap can leave the window's first responder on the shell chrome view, so
      // keys land in the tab-strip renderer (Esc dead until a click on the show).
      // win.focus() must NOT be used here — it focuses the shell renderer itself.
      // Focus the tab's webContents now and once more on the next tick (the snap's
      // responder change lands async). HTML fullscreen used to do this implicitly.
      wc.focus()
      setTimeout(() => {
        if (!wc.isDestroyed()) wc.focus()
      }, 50)
    } else {
      showFsRelease = setTimeout(() => {
        showFsRelease = null
        if (!wc.isDestroyed()) showChrome.setBleed?.(wc, false)
        if (win.isDestroyed()) return
        if (process.platform === 'darwin') {
          if (win.isSimpleFullScreen()) win.setSimpleFullScreen(false)
          win.setFullScreenable(true)
        }
      }, 150)
    }
  })

  // ── Presenter-view multi-screen show (registered inside registerSlidesIpc: shell
  // aggregate mode only calls this function) ──
  registerPresenterIpc()

}

let slidesProjectIpcRegistered = false

export function registerProjectIpc(): void {
  if (slidesProjectIpcRegistered) return
  slidesProjectIpcRegistered = true
  const core = new BackendCore()
  registerProjectService(core, { userDataDir: app.getPath('userData') })
  attachElectronBackend({ core, ipcMain, includeMethods: core.methods().filter((name) => name.startsWith('project:')) })
}

/** hidden export windows: webContents id -> the PDF path the renderer must write */
const headlessExportTargets = new HiddenPdfTargets()
export function consumeSlidesHeadlessExport(wcId: number): string | null {
  return headlessExportTargets.take(wcId)
}
/** settled by 'slides:headless-export-done' (or by the renderer dying) */
const headlessExportWaiters = new Map<number, (result: HeadlessSlidesReport) => void>()

interface HeadlessSlidesReport {
  ok: boolean
  error?: string
}

/**
 * Render `input` to `outPath` with no visible window: a hidden slides
 * renderer opens the deck through the normal pending-open queue, rasterizes
 * every visible page offscreen exactly as the File menu export does, and
 * hands the PNGs to the same hidden print window (main/pdf-export.ts).
 */
export async function exportSlidesPdfHeadless(
  input: string,
  outPath: string,
  timeoutMs = 300_000,
): Promise<void> {
  registerSlidesIpc()
  const win = new BrowserWindow({
    show: false,
    width: 1280,
    height: 840,
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  const wcId = win.webContents.id
  trackSlidesWebContents(win.webContents)
  pendingByWc.set(wcId, input)
  headlessExportTargets.set(wcId, resolve(outPath))
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    const report = await new Promise<HeadlessSlidesReport>((resolve) => {
      headlessExportWaiters.set(wcId, resolve)
      win.webContents.on('render-process-gone', (_event, details) =>
        resolve({ ok: false, error: `slides renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ ok: false, error: `slides export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      void win.webContents.loadURL(rendererUrl(runtime.rendererDevUrl, 'slides'))
    })
    if (!report.ok) throw new Error(report.error ?? 'slides export failed')
  } finally {
    if (timer) clearTimeout(timer)
    headlessExportWaiters.delete(wcId)
    headlessExportTargets.delete(wcId)
    pendingByWc.delete(wcId)
    if (!win.isDestroyed()) win.destroy()
  }
}

export function createSlidesWindow(openPath?: string | null): BrowserWindow {
  registerSlidesIpc()
  const win = new BrowserWindow({
    width: 1280,
    height: 840,
    title: 'GenOffice Slides',
    ...(process.platform === 'darwin'
      ? { titleBarStyle: 'hiddenInset' as const }
      : {
          titleBarStyle: 'hidden' as const,
          titleBarOverlay: { color: '#ffffff', symbolColor: '#444444', height: 40 },
        }),
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  trackSlidesWebContents(win.webContents)
  standaloneWindows.set(win.webContents.id, win)
  const standaloneWcId = win.webContents.id
  win.on('closed', () => standaloneWindows.delete(standaloneWcId))
  // The focused window owns the process-global menu-command target and the app
  // menu (the shell's tab manager re-claims both on its own window's focus)
  win.on('focus', () => {
    setActiveSlidesWebContents(win.webContents)
    installSlidesMenu()
  })
  // Titles are owned by the main process (initial file name, Save As updates);
  // the renderer's static <title> must not overwrite them
  win.on('page-title-updated', (event) => event.preventDefault())
  // Close guard for standalone-window mode (tab mode runs the same flow via the shell's tab-manager/window-close path)
  win.on('close', (event) => {
    if (!slidesIsDirty(win.webContents.id)) return
    event.preventDefault()
    void requestSlidesClose(win.webContents, win).then((proceed) => {
      // destroy() exits bypassing this handler (close() would re-enter the guard)
      if (proceed && !win.isDestroyed()) win.destroy()
    })
  })

  void win.loadURL(rendererUrl(runtime.rendererDevUrl, 'slides'))

  if (openPath) {
    win.setTitle(basename(openPath))
    // The launch file is still queued and the renderer opens it when it mounts
    // (consume-pending-open). Opening it here as well parses it twice: the two
    // results reach the renderer in either order, and the one it keeps may not
    // be the session's, so every edit addressed by element id silently fails.
    if (openPath !== pendingOpenPath) {
      win.webContents.once('did-finish-load', async () => {
        try {
          const result = await openAndBuild(win.webContents, openPath, 1280)
          win.webContents.send('slides:opened', result)
        } catch {
          /* ignore */
        }
      })
    }
  }
  return win
}

/** per-webContents background setter: opaque white while (re)loading, flipped
 * to transparent by consume-pending-open once the renderer has mounted, so the
 * vibrancy hole never shows the raw desktop behind an unpainted page */
const vibFlip = new Map<number, (color: string) => void>()

function armVibrancy(view: WebContentsView): void {
  if (process.platform !== 'darwin') return
  const setColor = (c: string) => view.setBackgroundColor(c)
  setColor('#ffffff')
  // view.webContents becomes undefined after destroy, so grab the id beforehand
  const wcId = view.webContents.id
  vibFlip.set(wcId, setColor)
  view.webContents.on('did-start-loading', () => setColor('#ffffff'))
  view.webContents.once('destroyed', () => vibFlip.delete(wcId))
}

/** Tab version of createSlidesWindow: same runtime/IPC, hosted in the shell's WebContentsView */
export function createSlidesView(openPath?: string | null): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  registerSlidesIpc()
  trackSlidesWebContents(view.webContents)
  armVibrancy(view)
  // The renderer calls consumePendingOpen on mount; use that to avoid a did-finish-load timing race
  if (openPath && existsSync(openPath)) pendingByWc.set(view.webContents.id, openPath)
  // mode=tab: the shell's tab strip owns the traffic lights / caption buttons,
  // so the ribbon must not reserve space for them
  void view.webContents.loadURL(rendererUrl(runtime.rendererDevUrl, 'slides', { mode: 'tab' }))
  return view
}

/** web-server mode: a browser tab registers like a desktop view tab (no
 *  vibrancy — that is a native-window surface). The bridge's tab object covers
 *  everything trackSlidesWebContents touches (id/destroyed/send). */
export function trackWebSlidesTab(webContents: WebContents, openPath?: string | null): void {
  registerSlidesIpc()
  trackSlidesWebContents(webContents)
  if (openPath && existsSync(openPath)) pendingByWc.set(webContents.id, openPath)
}

/** Items the shell injects into the File menu (e.g. Back to Home) */
let extraFileMenuItems: Electron.MenuItemConstructorOptions[] = []
export function setSlidesExtraFileMenuItems(items: Electron.MenuItemConstructorOptions[]): void {
  extraFileMenuItems = items
}

/** Tab mode: Cmd+W closes the current tab rather than the whole shell window */
let newDeckHook: (() => void) | null = null
/** the shell opens a new deck in a tab; a standalone window opens another window */
export function setSlidesNewDeckHook(fn: (() => void) | null): void {
  newDeckHook = fn
}

let closeActiveTabHook: (() => void) | null = null
export function setSlidesCloseTabHook(fn: (() => void) | null): void {
  closeActiveTabHook = fn
}

/** the toggles each tab last reported; a build reads the active tab's, a report from it patches the live menu */
const commandStateByWc = new Map<number, CommandMenuState>()

function menuTarget(): WebContents | undefined {
  return windowRefs.activeWebContents ?? BrowserWindow.getFocusedWindow()?.webContents
}

ipcMain.on('slides:command-state', (event, value: unknown) => {
  const id = event.sender.id
  if (!commandStateByWc.has(id)) event.sender.once('destroyed', () => commandStateByWc.delete(id))
  const next = toCommandMenuState(value)
  commandStateByWc.set(id, next)
  if (id !== menuTarget()?.id) return
  const menu = Menu.getApplicationMenu()
  if (!menu) return
  applyMenuChecks(menu, TOGGLE_COMMANDS, next)
  applyMenuEnabled(menu.items, next)
})

const TOGGLE_COMMANDS = (Object.keys(COMMANDS) as CommandId[]).filter(
  (id) => (COMMANDS[id] as CommandDef).toggle,
)

export function buildSlidesMenu(): Menu {
  // viaKey: the item's chord rather than a click on it, where the renderer treats the two apart
  const send = (cmd: CommandId, payload?: string, viaKey?: boolean) =>
    menuTarget()?.send('slides:menu', cmd, payload, viaKey)
  const isMac = process.platform === 'darwin'
  const labels = appMenuLabels(getUiLang())
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const hostLabels: Record<string, string> = {
    menuWindow: labels.window,
    menuSelectAll: labels.selectAll,
    menuNameWithAi: labels.nameWithAi,
  }
  const text = (key: string): string =>
    hostLabels[key] ?? (isMenuStringKey(key) ? tMenu(key) : tm(key as Parameters<typeof tm>[0]))
  const reported = (): CommandMenuState | undefined => {
    const id = menuTarget()?.id
    return id !== undefined ? commandStateByWc.get(id) : undefined
  }
  const checked = reported()?.checked
  const commandItem = (
    id: CommandId,
    label: string,
    payload?: string,
  ): Electron.MenuItemConstructorOptions => {
    const def: CommandDef = COMMANDS[id]
    const accelerator = payload === undefined ? acceleratorFor(id, isMac) : undefined
    return {
      label,
      ...(accelerator ? { accelerator } : {}),
      id: menuItemId(id, payload),
      enabled: !isMenuItemDisabled(reported(), id, payload),
      ...(def.toggle ? { type: 'checkbox' as const, checked: !!checked?.includes(id) } : {}),
      click: (item, _window, event) => {
        if (def.toggle) restoreMenuCheck(item, id, reported())
        send(id, payload, clickedByAccelerator(event))
      },
    }
  }
  const recent = readSlidesRecentFiles()
    .filter((p) => existsSync(p))
    .slice(0, 10)
  const slots: Record<MenuSlot, Electron.MenuItemConstructorOptions[]> = {
    'new-presentation': [
      {
        label: tMenu('menuNewPresentation'),
        ...(isMac ? { accelerator: 'Cmd+N' } : {}),
        click: () => (newDeckHook ? newDeckHook() : createSlidesWindow()),
      },
    ],
    'open-recent': [
      {
        id: OPEN_RECENT_MENU_ID,
        label: tMenu('menuOpenRecent'),
        submenu:
          recent.length > 0
            ? recent.map((p) => ({
                label: basename(p),
                toolTip: p,
                // picked from the user's own recent list: the renderer may open it
                click: () => {
                  const wc = menuTarget()
                  if (wc) sharedPathGrants().grant(wc.id, [p])
                  send('open-recent', p)
                },
              }))
            : [{ label: tMenu('menuNoRecent'), enabled: false }],
      },
    ],
    'open-new-window': [
      {
        // Detached second editor window on the same saved file: it attaches to
        // the shared session (openAndBuild), so both windows co-edit live
        label: tm('menuOpenNewWindow'),
        click: () => {
          const wc = menuTarget()
          const path = wc ? sessions.get(wc.id)?.path : undefined
          if (path) createSlidesWindow(path)
        },
      },
    ],
    'extra-file-items':
      extraFileMenuItems.length > 0 ? [{ type: 'separator' }, ...extraFileMenuItems] : [],
    // ⌘W / Ctrl+W closes the presentation, as in PowerPoint on both platforms
    // (Ctrl+F4 too: tab-keys.ts in the shell)
    close: [
      closeActiveTabHook
        ? {
            label: tm('menuClose'),
            accelerator: 'CmdOrCtrl+W',
            click: () => closeActiveTabHook?.(),
          }
        : { role: 'close', label: tm('menuClose') },
    ],
    settings: [{ type: 'separator' }, settingsMenuItem(labels)],
    'dev-tools': [{ type: 'separator' }, toggleDevToolsItem(labels)],
    // macOS keeps its own Minimize / Zoom / Bring All to Front; Windows has no Zoom or Front
    'window-items': isMac
      ? [{ role: 'minimize', label: labels.minimize }, { role: 'zoom' }, { role: 'front' }]
      : [{ label: labels.minimize, click: (_item, win) => win?.minimize() }],
  }
  const build = (nodes: readonly MenuNode[]): Electron.MenuItemConstructorOptions[] =>
    nodes.flatMap((node): Electron.MenuItemConstructorOptions[] => {
      if (node === '---') return [{ type: 'separator' }]
      if (typeof node === 'string')
        return [commandItem(node, text((COMMANDS[node] as CommandDef).menuKey ?? node))]
      if ('slot' in node) return slots[node.slot]
      if ('submenu' in node) return [{ label: text(node.submenu), submenu: build(node.items) }]
      if ('role' in node) return [{ role: node.role, label: text(node.label) }]
      return [commandItem(node.cmd, text(node.label), node.payload)]
    })
  const tops: readonly MenuTop[] = MENU_LAYOUT
  const template: Electron.MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    ...tops.map((top) => ({
      label: text(top.label),
      ...(top.role ? { role: top.role } : {}),
      submenu: build(top.items),
    })),
    helpMenuTemplate(labels),
  ]
  const menu = Menu.buildFromTemplate(template)
  applyMenuEnabled(menu.items, reported())
  return menu
}

export function installSlidesMenu(): void {
  Menu.setApplicationMenu(buildSlidesMenu())
}

/**
 * Attach a proxy to the main process's global fetch. Environment variables take priority;
 * otherwise, after app ready, read the system proxy via session.resolveProxy() (the critical
 * path for packaged builds launched by double-click).
 */
async function applyMainProcessProxy(): Promise<void> {
  const setDispatcher = async (proxyUrl: string) => {
    // spawned gsk CLI children do their own fetch and never see the
    // dispatcher below — forward the proxy to them via env
    setGskProxyUrl(proxyUrl)
    try {
      const { setGlobalDispatcher } = await import('undici')
      // loopback stays direct: a Custom provider on 127.0.0.1 must not ride
      // the proxy as an absolute-form request (genoffice#2084)
      setGlobalDispatcher(await createMainProcessProxyDispatcher(proxyUrl))
      // strip user:pass credentials before logging
      console.log('[proxy] main-process fetch via', proxyUrl.replace(/\/\/[^@/]*@/, '//***@'))
    } catch (e) {
      console.warn('[proxy] failed to set proxy dispatcher:', e)
    }
  }
  const envProxy =
    process.env.HTTPS_PROXY ||
    process.env.https_proxy ||
    process.env.HTTP_PROXY ||
    process.env.http_proxy ||
    process.env.ALL_PROXY ||
    process.env.all_proxy
  if (envProxy) {
    await setDispatcher(envProxy)
    return
  }
  // No environment variables: read the system proxy (requires app ready)
  try {
    await app.whenReady()
    // PAC/rule proxies answer per-host: probe the host the login flow, the
    // Genspark LLM proxy and the gsk CLI actually target
    const resolved = await electronSession.defaultSession.resolveProxy('https://www.genspark.ai/')
    // resolveProxy returns strings like "PROXY 127.0.0.1:1087" or "DIRECT"
    const m = /PROXY\s+([^;]+)/i.exec(resolved || '')
    if (m) {
      await setDispatcher(`http://${m[1].trim()}`)
    } else {
      console.log('[proxy] system proxy = DIRECT, no dispatcher set')
    }
  } catch (e) {
    console.warn('[proxy] resolveProxy failed:', e)
  }
}

export function startSlidesStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  // Optional debug switch: enable CDP only in dev with SLIDES_CDP_PORT explicitly set (for
  // automated testing/troubleshooting); packaged builds (isPackaged) are unaffected.
  if (!app.isPackaged && process.env.SLIDES_CDP_PORT) {
    app.commandLine.appendSwitch('remote-debugging-port', process.env.SLIDES_CDP_PORT)
    app.commandLine.appendSwitch('remote-allow-origins', '*')
  }
  // GENOFFICE_USER_DATA: test drivers point this at a scratch dir so automated
  // instances get their own userData AND single-instance lock (the lock is scoped
  // to userData), allowing parallel instances alongside a normal dev run.
  if (!app.isPackaged && process.env.GENOFFICE_USER_DATA) {
    app.setPath('userData', process.env.GENOFFICE_USER_DATA)
  }
  // The main process's Node fetch (undici) does not use the system proxy by default, so access
  // from mainland China to overseas LLM APIs like api.anthropic.com hits ETIMEDOUT on direct
  // connections. Route the global dispatcher through the proxy; the renderer (Chromium) uses
  // the system proxy on its own and is unaffected. Prefer environment variables (terminal
  // launches); packaged builds launched by double-click don't inherit terminal environment
  // variables, so fall back to Electron session.resolveProxy() reading the system proxy
  // settings.
  void applyMainProcessProxy()
  if (!app.requestSingleInstanceLock()) {
    app.quit()
    return
  }

  app.on('open-file', (event, path) => {
    event.preventDefault()
    if (app.isReady()) {
      const win = BrowserWindow.getAllWindows()[0]
      if (win) {
        openAndBuild(win.webContents, path, 1280).then((r) =>
          win.webContents.send('slides:opened', r),
        )
        win.focus()
      } else createSlidesWindow(path)
    } else pendingOpenPath = path
  })

  const argPath = process.argv.find((a) => a.toLowerCase().endsWith('.pptx'))
  if (argPath && existsSync(argPath)) pendingOpenPath = argPath

  app.whenReady().then(async () => {
    installRendererProtocol({ slides: join(__dirname, '../renderer') })
    setUiLang(normalizeLang(process.env.GENOFFICE_LANG ?? app.getLocale()))
    registerSlidesIpc()
    registerAiIpc()
    registerProjectIpc()
    Menu.setApplicationMenu(buildSlidesMenu())
    const win = createSlidesWindow(pendingOpenPath)
    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createSlidesWindow()
    })

    // Test-only: with SLIDES_SMOKE_SHOT=/path, take a screenshot after loading and quit
    if (!app.isPackaged && process.env.SLIDES_SMOKE_SHOT) {
      win.webContents.once('did-finish-load', async () => {
        await new Promise((r) => setTimeout(r, 1800))
        try {
          const info = await win.webContents.executeJavaScript(
            `({ thumbs: document.querySelectorAll('.thumb').length,` +
              ` canvases: document.querySelectorAll('canvas').length,` +
              ` empty: !!document.querySelector('.empty') })`,
          )

          console.log('SMOKE_INFO=' + JSON.stringify(info))
          const png = await win.webContents.capturePage()
          const { writeFileSync } = await import('node:fs')
          writeFileSync(process.env.SLIDES_SMOKE_SHOT!, png.toPNG())

          console.log('SMOKE_SHOT_OK')
        } catch (e) {
          console.error('SMOKE_ERR', e)
        }
        app.quit()
      })
    }
  })

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit()
  })
}
