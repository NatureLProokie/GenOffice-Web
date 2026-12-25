// Legacy import path. All hosts share the same PDFium instance and converters.
export type { ConvertPptxResult } from '@genoffice/pdf2docx'
export {
  convertPdfFileToPptxLocal,
  convertPdfFileToPptxLocalWithPrompt,
} from '@genoffice/backend-core/pdf/office-conversion'
