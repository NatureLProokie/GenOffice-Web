import { renderHtmlToDocx, type HtmlDocxHost } from '@genoffice/backend-core/html-docx-conversion'
import { PlaywrightDriver } from '@genoffice/html2docx/drivers/playwright'
import { launchNodeBrowser } from './browser-print'

/** Convert HTML in a pure Node host using the same browser based converter as the desktop app. */
export function convertHtmlToDocxInNode(html: string, documentPath: string | null): Promise<Uint8Array> {
  return renderHtmlToDocx(nodeHtmlDocxHost, { html, documentPath })
}

export const nodeHtmlDocxHost: HtmlDocxHost = {
  async open(viewport) {
    const browser = await launchNodeBrowser()
    try {
      const driver = await PlaywrightDriver.create(browser, viewport)
      // Closing the owned browser also closes its page and context.
      return { driver, close: () => browser.close() }
    } catch (error) {
      await browser.close().catch(() => {})
      throw error
    }
  },
}
