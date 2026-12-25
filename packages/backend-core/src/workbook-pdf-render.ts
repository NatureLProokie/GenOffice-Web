import { PDFDocument } from 'pdf-lib'
import type { WorkbookPageVariant, WorkbookPdfRequest } from '@genoffice/api-contract'
import { evenPageRanges, stitchPlan } from './pdf-page-variants'

export interface WorkbookPdfPrintOptions {
  landscape: boolean
  pageSize: string | { width: number; height: number }
  margins: { top: number; bottom: number; left: number; right: number }
  scale: number
  preferCSSPageSize: boolean
  printBackground: boolean
  pageRanges?: string
  displayHeaderFooter?: boolean
  headerTemplate?: string
  footerTemplate?: string
}

export interface WorkbookPdfWindow {
  loadHtml(html: string): Promise<void>
  printToPDF(options: WorkbookPdfPrintOptions): Promise<Uint8Array>
  destroy(): void | Promise<void>
}

function passOptions(
  request: WorkbookPdfRequest,
  templates: WorkbookPageVariant | undefined,
  pageRanges?: string,
): WorkbookPdfPrintOptions {
  return {
    landscape: request.landscape,
    pageSize: request.pageSize,
    margins: request.margins,
    scale: request.scale,
    preferCSSPageSize: true,
    printBackground: true,
    ...(pageRanges === undefined ? {} : { pageRanges }),
    ...(templates
      ? {
          displayHeaderFooter: true,
          headerTemplate: templates.headerTemplate ?? '<span></span>',
          footerTemplate: templates.footerTemplate ?? '<span></span>',
        }
      : {}),
  }
}

export async function renderWorkbookPdf(
  request: WorkbookPdfRequest,
  createWindow: () => WorkbookPdfWindow | Promise<WorkbookPdfWindow>,
): Promise<Buffer> {
  const window = await createWindow()
  try {
    await window.loadHtml(request.html)
    const oddTemplates =
      request.headerTemplate !== undefined || request.footerTemplate !== undefined
        ? request
        : undefined
    const hasFirst = request.firstPage !== undefined
    const hasEven = request.evenPages !== undefined
    const odd = await window.printToPDF(
      passOptions(request, oddTemplates ?? (hasFirst || hasEven ? {} : undefined)),
    )
    if (!hasFirst && !hasEven) return Buffer.from(odd)

    const oddDocument = await PDFDocument.load(odd)
    const total = oddDocument.getPageCount()
    const passes: Partial<Record<'odd' | 'first' | 'even', PDFDocument>> = { odd: oddDocument }
    if (hasFirst && total >= 1) {
      passes.first = await PDFDocument.load(
        await window.printToPDF(passOptions(request, request.firstPage, '1')),
      )
    }
    const ranges = evenPageRanges(total)
    if (hasEven && ranges) {
      passes.even = await PDFDocument.load(
        await window.printToPDF(passOptions(request, request.evenPages, ranges)),
      )
    }
    const merged = await PDFDocument.create()
    for (const step of stitchPlan(total, { hasFirst, hasEven })) {
      const source = passes[step.source]
      const [page] =
        source && step.index < source.getPageCount()
          ? await merged.copyPages(source, [step.index])
          : await merged.copyPages(oddDocument, [step.page - 1])
      if (page) merged.addPage(page)
    }
    return Buffer.from(await merged.save())
  } finally {
    await window.destroy()
  }
}
