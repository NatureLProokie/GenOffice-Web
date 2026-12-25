import assert from 'node:assert/strict'
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs'

const marker = 'LivePreview704'

async function editPreview(page) {
  await page.waitForFunction(
    () => window.__aidocs?.editor?.isEditable && document.querySelector('.doc-page'),
  )
  await page.evaluate((text) => {
    const editor = window.__aidocs.editor
    if (!editor.commands.insertContentAt(1, text))
      throw new Error('Could not edit the Docs document')
  }, marker)
  await page.locator('.doc-page').filter({ hasText: marker }).first().waitFor({ state: 'attached' })
  await page.waitForFunction(() => window.__aidocs.pagesSettled())
}

async function checkPdf(bytes, width, height, expectImage) {
  const task = getDocument({ data: Uint8Array.from(bytes), verbosity: 0 })
  try {
    const pdf = await task.promise
    assert.equal(pdf.numPages, 1, 'One preview sheet should produce one PDF page')
    const sheet = await pdf.getPage(1)
    const viewport = sheet.getViewport({ scale: 1 })
    assert(
      Math.abs(viewport.width - width / 20) < 2 && Math.abs(viewport.height - height / 20) < 2,
      'PDF paper differs from preview: ' +
        JSON.stringify([viewport.width, viewport.height, width / 20, height / 20]),
    )
    const text = (await sheet.getTextContent()).items
      .map((item) => item.str ?? '')
      .join('')
      .replace(/\s/g, '')
    assert(text.includes(marker), 'Unsaved preview missing from PDF: ' + text.slice(0, 180))
    assert(!text.includes('HiddenByPrintCSS'), 'Editor stylesheet did not hide skipped sheets')
    if (expectImage) {
      const ops = (await sheet.getOperatorList()).fnArray
      assert(
        ops.some((op) => op === OPS.paintImageXObject || op === OPS.paintInlineImageXObject),
        'PDF missing image',
      )
    }
  } finally {
    await task.destroy()
  }
}

export async function checkBrowserPrint(page) {
  await editPreview(page)
  const [target] = await Promise.all([
    page.evaluate(() => window.desktop.pickExportImagesTarget()),
    (async () => {
      const dialog = page.locator('#genoffice-web-dialog')
      await dialog
        .locator('[data-role="crumbs"]')
        .filter({ hasText: /\S/ })
        .waitFor({ timeout: 15000 })
      await dialog.locator('[data-role="ok"]').click()
    })(),
  ])
  assert(target?.pdfPath, 'Missing one-shot export target')
  await page.evaluate(() => window.__openPagePreview())
  await page
    .locator('.pagination-preview .pv-page')
    .filter({ hasText: marker })
    .first()
    .waitFor({ state: 'attached' })
  const result = await page.evaluate(async (path) => {
    const sheet = document.querySelector('.pagination-preview .pv-page')
    const width = Math.round(parseFloat(sheet.style.width) * 15)
    const height = Math.round(parseFloat(sheet.style.height) * 15)
    // The skipped sentinel is outside the active pagination preview.
    const sentinel = document.createElement('div')
    sentinel.className = 'pv-print-skip pv-page'
    sentinel.textContent = 'HiddenByPrintCSS'
    document.body.appendChild(sentinel)
    try {
      if (!(await window.__aidocs.exportPdfTo(path))) return { error: window.__aidocs.getStatus() }
      const pdf = await window.desktop.takeExportPdf(path)
      if ((await window.desktop.takeExportPdf(path)).ok) throw new Error('PDF was not single use')
      return { width, height, ...pdf }
    } finally {
      sentinel.remove()
    }
  }, target.pdfPath)
  assert(result?.ok, 'Browser print failed: ' + result?.error)
  await checkPdf(Buffer.from(result.base64, 'base64'), result.width, result.height, false)
  console.log('[web] Docs live unsaved preview, stylesheet and PDF page size passed')
}

export async function checkDesktopPrint(page) {
  await editPreview(page)
  await page.evaluate(() => window.__openPagePreview())
  await page.locator('.pv-page').filter({ hasText: marker }).first().waitFor({ state: 'attached' })
  const result = await page.evaluate(async () => {
    const sheet = document.querySelector('.pv-page')
    const width = Math.round(parseFloat(sheet.style.width) * 15)
    const height = Math.round(parseFloat(sheet.style.height) * 15)
    return { width, height, ...(await window.desktop.printPdfBuffer(width, height, 1)) }
  })
  assert(result.ok, 'Electron print failed: ' + result.error)
  await checkPdf(Buffer.from(result.base64, 'base64'), result.width, result.height, true)
  await page.evaluate(() => window.__aidocs.editor.commands.undo())
  console.log('[desktop] Docs live unsaved preview, embedded image and PDF page size passed')
}
