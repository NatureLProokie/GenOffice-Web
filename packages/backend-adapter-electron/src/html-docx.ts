import type { HtmlDocxHost } from '@genoffice/backend-core/html-docx-conversion'
import { assetBaseHref } from '@genoffice/backend-core/html/preview-document'
import { ElectronBrowserDriver } from '@genoffice/html2docx/drivers/electron'

export const electronHtmlDocxHost: HtmlDocxHost = {
  assetBaseHref,
  async open(viewport) {
    const driver = await ElectronBrowserDriver.create(viewport)
    return { driver, close: () => driver.close() }
  },
}
