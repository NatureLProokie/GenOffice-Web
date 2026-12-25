import { WebSocketServer, type WebSocket } from 'ws'
import type { IncomingMessage } from 'node:http'
import { clipboard, dialog, nativeImage } from 'electron'
import { readFile } from 'node:fs/promises'
import { basename } from 'node:path'
import { appForPath as appForFile } from '@genoffice/backend-core/app-routing'
import { browserEditorHost, isDocsPrintRequest } from '@genoffice/backend-adapter-web'
import { HOME_CHANNELS } from '../shared/home-api'
import { TABS_CHANNELS } from '../shared/tabs-api'
import { markDocsNewBlank, queueDocsPendingOpen } from '../../../docs/src/main/docs-main'
import { handOffBytes } from '../../../docs/src/main/byte-handoff'
import { createSheetsWebTab, setSheetsNewBlank } from '../../../sheets/src/main/sheets-main'
import { trackWebSlidesTab } from '../../../slides/src/main/slides-main'
import { trackWebTab as trackMarkdownTab } from '../../../markdown/src/main/markdown-main'
import { trackWebTab as trackPdfTab } from '../../../pdf/src/main/pdf-main'
import { trackWebTab as trackHtmlTab } from '../../../html/src/main/html-main'
import { decodeFrame, encodeFrame } from './serialize'
import { rewriteIn, rewriteOut } from './schemes'
import { WebTabContents, registerWebTab, unregisterWebTab } from './web-contents'
import {
  cancelWebDialogsFor,
  listWebDialogDir,
  resolveWebDialog,
  runWithWebDispatch,
  validateWebDialogPath,
  webDialogStartDirs,
} from './web-dialogs'
import { getInvokeHandler, getSendListeners } from './capture'
import type { WebBackendAdapter } from '@genoffice/backend-adapter-web'
import { webBackend } from './backend'

/**
 * The browser-side IPC transport. One WebSocket per browser tab; the tab is a
 * WebTabContents whose id keys the same per-tab state maps the desktop views
 * use. Frames are JSON text (encodeFrame/decodeFrame carry binaries as base64):
 *
 *   client → server: invoke (request/reply), send (fire-and-forget),
 *                    dialog-response / dialog-list (the web dialog overlay)
 *   server → client: event (main→renderer pushes), dialog (a native dialog
 *                    routed into the tab), dialog-list-reply, open-url
 */

export interface WebBridge {
  /** the renderer URL of one connected tab (for open-url composition) */
  tabUrl(tab: WebTabContents): string
  broadcast(channel: string, ...args: unknown[]): void
}

interface DispatchContext {
  tab: WebTabContents
  ws: WebSocket
  signal?: AbortSignal
}

type InvokeOverride = (ctx: DispatchContext, args: unknown[]) => Promise<unknown> | unknown

function sendOpenUrl(ctx: DispatchContext, url: string): void {
  ctx.ws.send(encodeFrame({ t: 'open-url', url }))
}

function isHomeTab(ctx: DispatchContext): boolean {
  try {
    return /^\/home(\/|$)/.test(new URL(ctx.tab.url, 'http://x').pathname)
  } catch {
    return false
  }
}

const HOME_TAB: { id: string; kind: 'home'; title: string; closable: boolean; active: boolean }[] =
  [{ id: 'home', kind: 'home', title: 'Home', closable: false, active: true }]

const invokeOverrides: Record<string, InvokeOverride> = {
  'win:new': (ctx, args) => {
    const app = appOfTab(ctx.tab)
    const openPath = typeof args[0] === 'string' && args[0] !== '' ? args[0] : null
    const suffix = openPath ? `?path=${encodeURIComponent(openPath)}` : '?new=1'
    ctx.ws.send(encodeFrame({ t: 'open-url', url: `/${app}/${suffix}` }))
    return undefined
  },
  'docs:collect-print-garbage': () => undefined,
  'docs:printers': () => [],
  'win:list': () => [],
  'win:focus': () => undefined,
  // the browser home page has no shell window / tab strip: one virtual Home tab
  [TABS_CHANNELS.list]: () => HOME_TAB,
  [TABS_CHANNELS.activate]: () => undefined,
  [TABS_CHANNELS.close]: () => undefined,
  [TABS_CHANNELS.showMenu]: () => undefined,
  [TABS_CHANNELS.showNewMenu]: () => undefined,
  [TABS_CHANNELS.showTabMenu]: () => undefined,
  [TABS_CHANNELS.showAppMenu]: () => undefined,
  [TABS_CHANNELS.detach]: () => undefined,
  [TABS_CHANNELS.tearOff]: () => false,
  [TABS_CHANNELS.dockTornWindow]: () => undefined,
  [TABS_CHANNELS.endTornDrag]: () => undefined,
  [TABS_CHANNELS.reorder]: () => undefined,
  [HOME_CHANNELS.revealPath]: () => undefined,
  [HOME_CHANNELS.openHelp]: (ctx) => {
    sendOpenUrl(ctx, '/home/?mode=help')
    return undefined
  },
  // model management lives in the Home tab's Settings modal: open it in place
  // on the home page, or open the home page with that section preselected
  'ai:open-model-settings': (ctx) => {
    if (isHomeTab(ctx)) ctx.tab.deliver(HOME_CHANNELS.openSettings, [{ section: 'aiModel' }])
    else sendOpenUrl(ctx, '/home/?settings=aiModel')
    return undefined
  },
  'ai:open-skills-settings': (ctx) => {
    if (isHomeTab(ctx)) ctx.tab.deliver(HOME_CHANNELS.openSettings, [{ section: 'skills' }])
    else sendOpenUrl(ctx, '/home/?settings=skills')
    return undefined
  },
}

function appOfTab(tab: WebTabContents): string {
  const m = /^\/([a-z]+)\//.exec(new URL(tab.url, 'http://x').pathname)
  return m?.[1] ?? 'docs'
}

/** parse /<app>/?path=…|?new=1 and run the app's web-tab registration. Every
 *  app registers its IPC here (the desktop equivalent happens inside the first
 *  createXxxView, which web mode never calls); the ?path=/?new=1 seeding then
 *  matches what view creation would have queued. */
function seedTabFromUrl(tab: WebTabContents): void {
  let url: URL
  try {
    url = new URL(tab.url, 'http://localhost')
  } catch {
    return
  }
  const app = url.pathname.split('/')[1]
  const path = url.searchParams.get('path') || undefined
  const isNew = url.searchParams.get('new') === '1'
  if (app === 'docs') {
    if (path) queueDocsPendingOpen(tab.id, path)
    if (isNew) markDocsNewBlank(tab.id)
  } else if (app === 'sheets') {
    createSheetsWebTab(tab.asWebContents(), path)
    if (isNew) setSheetsNewBlank()
  } else if (app === 'slides') {
    trackWebSlidesTab(tab.asWebContents(), path)
  } else if (app === 'markdown') {
    trackMarkdownTab(tab.asWebContents(), path)
  } else if (app === 'pdf') {
    if (path || !isNew) trackPdfTab(tab.asWebContents(), path)
  } else if (app === 'html') {
    trackHtmlTab(tab.asWebContents(), path)
  }
}

function makeEvent(tab: WebTabContents): { sender: WebTabContents; senderId: number } {
  return { sender: tab, senderId: tab.id }
}

// desktop handlers push these follow-up events to Electron webContents only;
// browser tabs need the same push over their WebSocket bridge
const EVENT_AFTER_INVOKE: Record<string, (args: unknown[], value: unknown) => [string, unknown[]]> =
  {
    [HOME_CHANNELS.setTheme]: (args) => ['app:theme-changed', [args[0]]],
    [HOME_CHANNELS.setDocumentTheme]: (args) => ['app:document-theme-changed', [args[0]]],
    [HOME_CHANNELS.setLanguage]: (args) => ['app:language-changed', [args[0]]],
    [HOME_CHANNELS.setAiPanelPrefs]: (_args, value) => ['app:ai-panel-prefs-changed', [value]],
    'app:set-ai-panel-prefs': (_args, value) => ['app:ai-panel-prefs-changed', [value]],
  }

async function dispatchInvoke(
  ctx: DispatchContext,
  id: number | undefined,
  channel: string,
  rawArgs: unknown[],
  wss: WebSocketServer,
  backend: WebBackendAdapter | null,
): Promise<void> {
  let value: unknown
  const startedAt = Date.now()
  const args = isDocsPrintRequest(channel) ? rawArgs : rewriteIn(appOfTab(ctx.tab), rawArgs) as unknown[]
  try {
    // AsyncLocalStorage scopes the dialog patch to this dispatch's own await
    // chain: a concurrent desktop IPC dispatch keeps its native dialogs
    value = await runWithWebDispatch(ctx.tab, async () => {
      const override = invokeOverrides[channel]
      if (override) return override(ctx, args)
      // Backend-core owns the migrated capabilities; the Electron-captured
      // handlers remain as the gradual-migration fallback for everything else.
      if (backend?.has(channel)) {
        const params = args.length <= 1 ? args[0] : args
        return backend.invoke(channel, params, {
          transport: 'web',
          senderId: ctx.tab.id,
          signal: ctx.signal,
          meta: { url: ctx.tab.url },
          handoffBytes: (bytes) => handOffBytes(Buffer.from(bytes)),
          editor: browserEditorHost((url) => sendOpenUrl(ctx, url)),
          openFile: async (filePath) => {
            const target = appForFile(filePath)
            if (target) {
              sendOpenUrl(ctx, '/' + target + '/?path=' + encodeURIComponent(filePath))
            } else {
              ctx.ws.send(
                encodeFrame({
                  t: 'download-url',
                  url: rewriteOut(appOfTab(ctx.tab), handOffBytes(await readFile(filePath))),
                  name: basename(filePath),
                }),
              )
            }
            return true
          },
          openExternal: (url) => {
            sendOpenUrl(ctx, url)
          },
          writeClipboardImage: ({ dataBase64, html }) => {
            const image = nativeImage.createFromBuffer(Buffer.from(dataBase64, 'base64'))
            if (image.isEmpty()) return false
            clipboard.write({ image, html })
            return true
          },
          dialog: {
            showOpenDialog: (options) =>
              dialog.showOpenDialog(options as Parameters<typeof dialog.showOpenDialog>[0]),
            showSaveDialog: (options) =>
              dialog.showSaveDialog(options as Parameters<typeof dialog.showSaveDialog>[0]),
            showMessageBox: async (options) => {
              const result = await dialog.showMessageBox(
                options as Parameters<typeof dialog.showMessageBox>[0],
              )
              return { response: result.response, checkboxChecked: result.checkboxChecked }
            },
          },
          emit: (eventChannel, payload) => ctx.tab.deliver(eventChannel, [payload]),
          broadcast: (eventChannel, payload) =>
            broadcastWebEvent(wss, eventChannel, payload === undefined ? [] : [payload]),
        })
      }
      const handler = getInvokeHandler(channel)
      if (!handler) throw new Error(`No handler for "${channel}"`)
      return handler(makeEvent(ctx.tab), ...args)
    })
  } catch (err) {
    if (id === undefined) console.error(`[web] send handler ${channel}:`, err)
    else ctx.ws.send(encodeFrame({ t: 'reply', id, ok: false, error: String(err) }))
    return
  } finally {
    const took = Date.now() - startedAt
    if (took > 300) console.log(`[web] invoke ${channel} took ${took}ms`)
  }
  if (id !== undefined) {
    ctx.ws.send(
      encodeFrame({ t: 'reply', id, ok: true, value: rewriteOut(appOfTab(ctx.tab), value) }),
    )
  }
  const followUp = EVENT_AFTER_INVOKE[channel]
  if (followUp) {
    const [eventChannel, eventArgs] = followUp(args, value)
    broadcastWebEvent(wss, eventChannel, eventArgs)
  }
}

function dispatchSend(
  ctx: DispatchContext,
  channel: string,
  rawArgs: unknown[],
  wss: WebSocketServer,
  backend: WebBackendAdapter | null,
): void {
  if (backend?.has(channel)) {
    void dispatchInvoke(ctx, undefined, channel, rawArgs, wss, backend)
    return
  }
  const listeners = getSendListeners(channel)
  const args = rewriteIn(appOfTab(ctx.tab), rawArgs) as unknown[]
  runWithWebDispatch(ctx.tab, () => {
    for (const listener of listeners) {
      try {
        listener(makeEvent(ctx.tab), ...args)
      } catch (err) {
        console.error(`[web] send handler ${channel}:`, err)
      }
    }
  })
}

async function dispatchDialogList(
  ctx: DispatchContext,
  id: number,
  dir: unknown,
  exts: unknown,
): Promise<void> {
  const entries =
    typeof dir === 'string'
      ? await listWebDialogDir(dir, Array.isArray(exts) ? (exts as string[]) : [])
      : []
  ctx.ws.send(encodeFrame({ t: 'dialog-list-reply', id, entries }))
}

export function attachWebBridge(
  wss: WebSocketServer,
  options: { tabUrl: (tab: WebTabContents) => string; backend?: WebBackendAdapter },
): void {
  const backend = options.backend ?? webBackend()
  wss.on('connection', (ws: WebSocket, req: IncomingMessage) => {
    const connection = new AbortController()
    const tab = new WebTabContents(req.url ?? '/')
    const app = appOfTab(tab)
    tab.deliver = (channel, args) => {
      if (ws.readyState === ws.OPEN) {
        ws.send(encodeFrame({ t: 'event', channel, args: rewriteOut(app, args) }))
      }
    }
    registerWebTab(tab)
    seedTabFromUrl(tab)

    ws.on('message', (data: Buffer) => {
      let frame: Record<string, unknown>
      try {
        frame = decodeFrame(data.toString('utf8'))
      } catch {
        return
      }
      const t = frame.t
      if (t === 'invoke' && typeof frame.channel === 'string') {
        void dispatchInvoke(
          { tab, ws, signal: connection.signal },
          Number(frame.id),
          frame.channel,
          Array.isArray(frame.args) ? frame.args : [],
          wss,
          backend,
        )
      } else if (t === 'send' && typeof frame.channel === 'string') {
        dispatchSend(
          { tab, ws, signal: connection.signal },
          frame.channel,
          Array.isArray(frame.args) ? frame.args : [],
          wss,
          backend,
        )
      } else if (t === 'dialog-response' && Number.isFinite(Number(frame.id))) {
        resolveWebDialog(Number(frame.id), frame.result as never, tab)
      } else if (t === 'dialog-list' && Number.isFinite(Number(frame.id))) {
        void dispatchDialogList({ tab, ws }, Number(frame.id), frame.dir, frame.exts)
      } else if (t === 'dialog-start-dirs' && Number.isFinite(Number(frame.id))) {
        ws.send(
          encodeFrame({
            t: 'dialog-start-dirs-reply',
            id: frame.id,
            dirs: webDialogStartDirs(
              typeof frame.defaultPath === 'string' ? frame.defaultPath : undefined,
            ),
          }),
        )
      } else if (t === 'dialog-validate' && Number.isFinite(Number(frame.id))) {
        const kind = frame.kind === 'save' ? 'save' : 'open'
        const p = validateWebDialogPath(String(frame.path ?? ''), kind)
        ws.send(encodeFrame({ t: 'dialog-validate-reply', id: frame.id, path: p }))
      }
    })

    const close = () => {
      connection.abort()
      cancelWebDialogsFor(tab)
      unregisterWebTab(tab)
      tab.destroy()
    }
    ws.on('close', close)
    ws.on('error', close)
  })
  void options
}

/** push to every connected browser tab (settings/language style broadcasts) */
export function broadcastWebEvent(wss: WebSocketServer, channel: string, args: unknown[]): void {
  for (const client of wss.clients) {
    if (client.readyState === client.OPEN) client.send(encodeFrame({ t: 'event', channel, args }))
  }
}
