// Legacy import path. All hosts share the same PDFium instance and converters.
export type { ConvertXlsxResult } from '@genoffice/pdf2docx'
export {
  convertPdfFileToXlsxLocal,
  convertPdfFileToXlsxLocalWithPrompt,
} from '@genoffice/backend-core/pdf/office-conversion'
