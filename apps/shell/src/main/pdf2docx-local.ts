// Legacy import path. All hosts share the same PDFium instance and converters.
export type { ConvertResult, PageResult } from '@genoffice/pdf2docx'
export { PdfLoadError } from '@genoffice/pdf2docx'
export { ensureOcrEngine } from '@genoffice/backend-core/pdf/ocr'
export {
  ensurePdfium,
  convertWithPasswordRetry,
  convertPdfFileToDocxLocal,
  convertPdfFileToDocxLocalWithPrompt,
} from '@genoffice/backend-core/pdf/office-conversion'
