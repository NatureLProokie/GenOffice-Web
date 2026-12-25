import { launchNodeBrowser } from './browser-print'
import type { WebHeadlessExportRequest } from './standalone'

/** Run the same export that the interactive editor uses. The isolated
 * Chromium context only talks to the adapter that scheduled the job. */
export async function renderWebHeadlessExport(request: WebHeadlessExportRequest): Promise<void> {
  const { signal, completion, cookie, url } = request
  signal.throwIfAborted()
  const browser = await launchNodeBrowser()
  const close = () => browser.close().catch(() => {})
  const abort = () => {
    void close()
  }
  signal.addEventListener('abort', abort, { once: true })
  try {
    signal.throwIfAborted()
    const origin = new URL(url).origin
    const socketOrigin = origin.replace(/^http/, 'ws')
    const context = await browser.newContext({ serviceWorkers: 'block' })
    await context.addCookies([{ ...cookie, url: origin, httpOnly: true, sameSite: 'Strict' }])
    await context.route('**/*', (route) => {
      return new URL(route.request().url()).origin === origin ? route.continue() : route.abort()
    })
    await context.routeWebSocket(
      (target) => target.origin !== socketOrigin,
      (socket) => socket.close(),
    )
    const page = await context.newPage()
    const response = await page.goto(url, { waitUntil: 'domcontentloaded' })
    if (!response?.ok()) throw new Error('Could not load the background editor.')
    await completion
  } finally {
    signal.removeEventListener('abort', abort)
    await close()
  }
}
