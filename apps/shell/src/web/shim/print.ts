import type { PrintSlidesOp } from '../../../../slides/src/shared/ipc'
import { buildPrintDocumentHtml } from '../../../../slides/src/shared/print-html'

/** Sheets and Slides supply a laid-out print document. Never execute its scripts. */
async function printDocument(html: string) {
  const frame = document.createElement('iframe')
  frame.setAttribute('sandbox', 'allow-same-origin allow-modals')
  frame.setAttribute('aria-hidden', 'true')
  frame.style.cssText =
    'position:fixed;left:-10000px;top:0;width:1024px;height:768px;border:0;pointer-events:none'
  const ready = new Promise<void>((resolve) => {
    frame.onload = () => resolve()
  })
  frame.srcdoc = html
  document.body.appendChild(frame)
  let timer: number | undefined
  try {
    await Promise.race([
      ready,
      new Promise<never>((_, reject) => {
        timer = window.setTimeout(() => reject(new Error('Print preview timed out')), 30000)
      }),
    ])
    const doc = frame.contentDocument
    const target = frame.contentWindow
    if (!doc || !target) throw new Error('Unable to prepare print document')
    await doc.fonts.ready
    await Promise.all(Array.from(doc.images, (image) => image.decode()))
    target.print()
  } finally {
    window.clearTimeout(timer)
    frame.remove()
  }
}

export async function printInBrowser(channel: string, payload: unknown) {
  try {
    if (channel === 'workbook:print') {
      const { html } = payload as { html: string }
      await printDocument(html)
    } else if (channel === 'slides:print') {
      const { pngsBase64, widthPx, heightPx, ...settings } = payload as PrintSlidesOp
      await printDocument(
        buildPrintDocumentHtml({
          ...settings,
          layout: settings.layout ?? 'full',
          srcs: pngsBase64.map((data) => 'data:image/png;base64,' + data),
          ratio: widthPx / heightPx,
        }),
      )
    } else {
      // Docs and PDF have already mounted their own print-only page tree.
      window.print()
    }
    return { ok: true }
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) }
  }
}
