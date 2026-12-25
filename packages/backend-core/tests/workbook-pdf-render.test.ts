import { describe, expect, it, vi } from 'vitest'
import { PDFDocument } from 'pdf-lib'
import { renderWorkbookPdf, type WorkbookPdfPrintOptions } from '../src/workbook-pdf-render'

async function pdfWithPages(count: number): Promise<Uint8Array> {
  const document = await PDFDocument.create()
  for (let index = 0; index < count; index += 1) document.addPage([100, 100])
  return document.save()
}

describe('shared workbook PDF renderer', () => {
  it('uses one render pass when no header/footer variants are requested', async () => {
    const printToPDF = vi.fn(async () => pdfWithPages(1))
    const destroy = vi.fn()
    const output = await renderWorkbookPdf(
      {
        sessionId: 'workbook-1',
        fileName: 'book.pdf',
        html: '<html><body>book</body></html>',
        landscape: false,
        pageSize: 'A4',
        margins: { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 },
        scale: 1,
      },
      () => ({ loadHtml: vi.fn(), printToPDF, destroy }),
    )

    expect((await PDFDocument.load(output)).getPageCount()).toBe(1)
    expect(printToPDF).toHaveBeenCalledTimes(1)
    expect(destroy).toHaveBeenCalledOnce()
  })

  it('prints first and even page variants and stitches the pages into order', async () => {
    const passes: WorkbookPdfPrintOptions[] = []
    const rendered = [await pdfWithPages(3), await pdfWithPages(1), await pdfWithPages(1)]
    const printToPDF = vi.fn(async (options: WorkbookPdfPrintOptions) => {
      passes.push(options)
      return rendered[passes.length - 1]!
    })
    const output = await renderWorkbookPdf(
      {
        sessionId: 'workbook-2',
        fileName: 'book.pdf',
        html: '<html><body>book</body></html>',
        landscape: false,
        pageSize: 'A4',
        margins: { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 },
        scale: 1,
        headerTemplate: '<span>odd</span>',
        firstPage: { headerTemplate: '<span>first</span>' },
        evenPages: { headerTemplate: '<span>even</span>' },
      },
      () => ({ loadHtml: vi.fn(), printToPDF, destroy: vi.fn() }),
    )

    expect((await PDFDocument.load(output)).getPageCount()).toBe(3)
    expect(passes.map((pass) => pass.pageRanges)).toEqual([undefined, '1', '2'])
    expect(passes.map((pass) => pass.headerTemplate)).toEqual([
      '<span>odd</span>',
      '<span>first</span>',
      '<span>even</span>',
    ])
  })
})
