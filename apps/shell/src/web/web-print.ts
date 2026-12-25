import { randomUUID } from 'node:crypto'
import { BrowserWindow, session } from 'electron'
import { editorPrintSource } from '@genoffice/backend-adapter-web'
import type { DocsPdfHostOptions } from '@genoffice/backend-core'
import { tokenCookieName } from './static'
import { webShareActiveHandle } from './share'

/** The shared Docs service supplies validated geometry and the live browser
 * preview. Give every job an isolated, script-free Chromium session. */
export const webPrintToPDF: NonNullable<DocsPdfHostOptions['render']> = async (
  { signal },
  request,
) => {
  const config = webShareActiveHandle()?.config
  if (!config?.token) throw new Error('Web sharing is not running.')
  const host = config.host === '0.0.0.0' ? '127.0.0.1' : config.host === '::' ? '::1' : config.host
  const address = host.includes(':') ? '[' + host + ']' : host
  const source = editorPrintSource(
    request.html ?? '',
    'http://' + address + ':' + config.port + '/docs/',
    {
      cookie: tokenCookieName(config.port) + '=' + config.token,
    },
  )
  const printSession = session.fromPartition('docs-print-' + randomUUID(), { cache: false })
  const win = new BrowserWindow({
    show: false,
    webPreferences: {
      session: printSession,
      sandbox: true,
      javascript: false,
      backgroundThrottling: false,
    },
  })
  const destroy = () => {
    if (!win.isDestroyed()) win.destroy()
  }
  try {
    signal?.throwIfAborted()
    signal?.addEventListener('abort', destroy, { once: true })
    printSession.protocol.handle('http', (req) => source.respond(req.url, req.method, signal))
    await win.loadURL(source.url)
    return await win.webContents.printToPDF({
      printBackground: true,
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
      pageSize: { width: request.widthTwips / 1440, height: request.heightTwips / 1440 },
      scale: request.scale ?? 1,
    })
  } finally {
    signal?.removeEventListener('abort', destroy)
    destroy()
    printSession.protocol.unhandle('http')
  }
}
