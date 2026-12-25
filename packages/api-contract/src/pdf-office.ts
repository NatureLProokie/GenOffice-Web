export type PdfOfficeFormat = 'docx' | 'pptx' | 'xlsx' | 'md' | 'html'

export interface PdfOfficeConvertRequest {
  path: string
  format: PdfOfficeFormat
  password?: string
}

export interface PdfOfficeRunRequest {
  format: PdfOfficeFormat
  password?: string
  targetPath?: string
}

export type PdfOfficeConvertResult =
  | {
      ok: true
      format: PdfOfficeFormat
      bytes: Uint8Array
      pages: number
      warnings: string[]
      pageResults: unknown[]
      scannedDocument: boolean
    }
  | {
      ok: false
      error: string
      errorCode: 'password-required' | 'unsupported' | 'corrupt' | 'conversion-failed'
    }

export type PdfOfficeRunResult =
  | (Omit<Extract<PdfOfficeConvertResult, { ok: true }>, 'bytes'> & {path: string})
  | {ok: false; canceled: true}
  | {ok: false; error: string; errorCode?: Extract<PdfOfficeConvertResult,{ok:false}>['errorCode']; targetPath?: string}
