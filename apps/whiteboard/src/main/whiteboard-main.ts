import {
  BrowserWindow,
  WebContentsView,
  clipboard,
  dialog,
  ipcMain,
  nativeImage,
  shell,
  type OpenDialogOptions,
  type SaveDialogOptions,
  type WebContents,
} from 'electron'
import type { ApiContext, ApiDialogContext } from '@genoffice/api-contract'
import { BackendCore } from '@genoffice/backend-core/core'
import { attachElectronBackend } from '@genoffice/backend-adapter-electron'
import {
  createWhiteboardRuntimeService,
  type WhiteboardRuntimeService,
} from '@genoffice/backend-core/whiteboard/runtime-service'
import { rendererUrl } from '@genoffice/electron-utils'
import type { InsertTarget, Theme } from '../shared/api'
import type { BoardPicture } from './board-picture'

interface Runtime {
  preloadPath: string
  rendererUrl?: string
  language(): string
  theme(): Theme
  aiModelSettings?: boolean
  insertPicture?(wc: WebContents, target: InsertTarget, picture: BoardPicture): Promise<void>
  defaultDir(): string
  recoveryDir(): string
  saved?(wc: WebContents, filePath: string): void
}

let runtime: Runtime
let service: WhiteboardRuntimeService
let backend: BackendCore | undefined
let moduleBackend: BackendCore | undefined
let ipcRequested = false
let ipcAttached = false
const clients = new Map<number, { contents: WebContents; context: ApiContext }>()

function dialogFor(contents: WebContents, host?: BrowserWindow): ApiDialogContext {
  const parent = () =>
    host ?? BrowserWindow.fromWebContents(contents) ?? BrowserWindow.getFocusedWindow()
  return {
    showOpenDialog: (options = {}) => {
      const window = parent()
      return window
        ? dialog.showOpenDialog(window, options as OpenDialogOptions)
        : dialog.showOpenDialog(options as OpenDialogOptions)
    },
    showSaveDialog: (options = {}) => {
      const window = parent()
      return window
        ? dialog.showSaveDialog(window, options as SaveDialogOptions)
        : dialog.showSaveDialog(options as SaveDialogOptions)
    },
    showMessageBox: (options) => {
      const window = parent()
      return window ? dialog.showMessageBox(window, options) : dialog.showMessageBox(options)
    },
  }
}

function contextFor(contents: WebContents): ApiContext {
  const client = clients.get(contents.id)
  if (!client) throw new Error('Whiteboard session is unavailable.')
  return client.context
}

function contentsFor(context: ApiContext): WebContents {
  const client = typeof context.senderId === 'number' ? clients.get(context.senderId) : undefined
  if (!client || client.contents.isDestroyed())
    throw new Error('Whiteboard session is unavailable.')
  return client.contents
}

export function configureWhiteboard(options: Runtime): void {
  runtime = options
  service ??= createWhiteboardRuntimeService({
    defaultSaveDir: () => runtime.defaultDir(),
    recoveryDir: () => runtime.recoveryDir(),
    language: () => runtime.language(),
    theme: () => runtime.theme(),
    get aiModelSettings() {
      return runtime.aiModelSettings
    },
    get insertPicture() {
      if (!runtime.insertPicture) return undefined
      return (context: ApiContext, target: InsertTarget, picture: BoardPicture) =>
        runtime.insertPicture!(contentsFor(context), target, picture)
    },
    saved: (context, path) => {
      const client =
        typeof context.senderId === 'number' ? clients.get(context.senderId) : undefined
      if (client && !client.contents.isDestroyed()) runtime.saved?.(client.contents, path)
    },
    openExternal: async (url) => {
      await shell.openExternal(url)
    },
    copyPicture: (_context, picture) =>
      clipboard.writeImage(nativeImage.createFromDataURL(picture.dataUrl)),
    exportPdf: async (html) => {
      const { printWhiteboardHtml } = await import('./pdf-export')
      return printWhiteboardHtml(html)
    },
  })
  if (backend) service.register(backend)
  else {
    moduleBackend ??= new BackendCore()
    service.register(moduleBackend)
  }
  if (ipcRequested) registerWhiteboardIpc()
}

export function registerWhiteboardBackend(core: BackendCore): void {
  backend = core
  if (service) service.register(core)
}

export const legacyVisioMessage = (): string => service.legacyVisioMessage()
export const backUpWhiteboards = (): Promise<void> => service.backUp()
export const discardWhiteboardRecovery = (contents: WebContents): Promise<void> =>
  clients.has(contents.id) ? service.discardRecovery(contextFor(contents)) : Promise.resolve()

export function createWhiteboardView(path?: string, folder?: string): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
    },
  })
  trackWhiteboardTab(view.webContents, path, folder)
  const contents = view.webContents
  contents.setWindowOpenHandler(() => ({ action: 'deny' }))
  contents.on('will-navigate', (event) => event.preventDefault())
  void contents.loadURL(rendererUrl(runtime.rendererUrl, 'whiteboard')).catch((error: unknown) => {
    if (!contents.isDestroyed()) console.error('[whiteboard] Failed to load renderer:', error)
  })
  return view
}

export function trackWhiteboardTab(
  contents: WebContents,
  path?: string | null,
  folder?: string,
): void {
  if (clients.has(contents.id)) return
  const context: ApiContext = {
    transport: 'electron',
    senderId: contents.id,
    dialog: dialogFor(contents),
    emit: (channel, payload) => {
      if (!contents.isDestroyed()) contents.send(channel, payload)
    },
  }
  clients.set(contents.id, { contents, context })
  service.track(context, path, folder)
  contents.once('destroyed', () => {
    service.forget(context)
    clients.delete(contents.id)
  })
  contents.on('render-process-gone', () => void service.backUpSession(context))
}

export function registerWhiteboardIpc(): void {
  ipcRequested = true
  const core = backend ?? moduleBackend
  if (!service || !core || ipcAttached) return
  attachElectronBackend({
    core,
    ipcMain,
    includeMethods: core.methods().filter((method) => method.startsWith('whiteboard:')),
    acceptSend: ({sender, senderFrame}) => sender?.id !== undefined && senderFrame === sender.mainFrame && clients.has(sender.id),
    contextForEvent: ({ sender, senderFrame }) => {
      if (!sender || senderFrame !== sender.mainFrame) throw new Error('Invalid whiteboard frame.')
      return contextFor(sender as WebContents)
    },
  })
  ipcAttached = true
}

export function whiteboardIsDirty(id: number): boolean {
  const client = clients.get(id)
  return !!client && service.isDirty(client.context)
}

export const whiteboardBoard = (contents: WebContents) => service.board(contextFor(contents))
export const applyWhiteboardOps = (contents: WebContents, ops: unknown[], atomic: boolean) =>
  service.applyOps(contextFor(contents), ops, atomic)
export const saveWhiteboardTo = (contents: WebContents, path: string): Promise<void> =>
  service.saveTo(contextFor(contents), path)
export function whiteboardFileRenamed(contents: WebContents, path: string): void {
  if (clients.has(contents.id)) service.fileRenamed(contextFor(contents), path)
}
export function requestWhiteboardSave(contents: WebContents, asCopy = false): void {
  service.requestSave(contextFor(contents), asCopy)
}
export function requestWhiteboardClose(
  contents: WebContents,
  host: BrowserWindow,
): Promise<boolean> {
  if (!clients.has(contents.id)) return Promise.resolve(true)
  return service.requestClose(contextFor(contents), dialogFor(contents, host))
}
