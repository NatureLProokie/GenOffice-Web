import { readFileSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { ensureOcrEngine } from './ocr'
import { basename } from 'node:path'
import {
  convertPdfToDocx,
  convertPdfToPptx,
  convertPdfToXlsx,
  PdfLoadError,
} from '@genoffice/pdf2docx'
import type { ConvertOptions, OcrEngine, PdfiumModule } from '@genoffice/pdf2docx'
import { docxSemanticHtml, docxSemanticMarkdown } from '../docx-text-export'
import { pdfiumWasmPath } from './wasm-path'
import type { PdfOfficeFormat, PdfOfficeConvertResult } from '@genoffice/api-contract'

export type { PdfOfficeFormat } from '@genoffice/api-contract'

export type PdfOfficeConversionResult = PdfOfficeConvertResult

export function isPdfOfficeFormat(value: unknown): value is PdfOfficeFormat {
  return (
    value === 'docx' || value === 'md' || value === 'html' || value === 'pptx' || value === 'xlsx'
  )
}

/** Present degradation consistently to both native and browser clients. */
export function officeNotice(result: Extract<PdfOfficeConvertResult, { ok: true }>) {
  const pages = result.pageResults as { page: number; status: string }[]
  const text = result.format !== 'pptx' && result.format !== 'xlsx'
  return {
    scanned:
      result.format === 'md'
        ? pages.length > 0 && pages.every((p) => p.status === 'scanned')
        : result.scannedDocument,
    fallback: pages
      .filter((p) => p.status !== 'ok' && (!text || p.status !== 'ocr'))
      .map((p) => p.page),
    ocr: text ? pages.filter((p) => p.status === 'ocr').map((p) => p.page) : [],
  }
}

export interface PdfOfficeConversionOptions {
  pdfium?: () => Promise<PdfiumModule>
  ocr?: () => OcrEngine | null
  onProgress?: (page: number, total: number) => void
}

let pdfiumPromise: Promise<PdfiumModule> | null = null

/** Load PDFium once for both the shared conversion service and PDF previews. */
export function ensurePdfium(): Promise<PdfiumModule> {
  pdfiumPromise ??= (async () => {
    const { init } = (await import('@embedpdf/pdfium')) as unknown as {
      init(overrides: object): Promise<object>
    }
    const raw = readFileSync(pdfiumWasmPath())
    const wasmBinary = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength)
    const wrapped = (await init({ wasmBinary, thisProgram: 'genoffice-pdf' })) as {
      pdfium?: unknown
    }
    const module = (wrapped.pdfium ?? wrapped) as PdfiumModule & { _PDFiumExt_Init(): void }
    module._PDFiumExt_Init()
    return module
  })()
  return pdfiumPromise
}

const converters = { docx: convertPdfToDocx, pptx: convertPdfToPptx, xlsx: convertPdfToXlsx }
type ArchiveFormat = keyof typeof converters

async function convertOfficeDocument<F extends ArchiveFormat>(
  bytes: Uint8Array,
  format: F,
  password: string | undefined,
  options: PdfOfficeConversionOptions,
): Promise<Awaited<ReturnType<(typeof converters)[F]>>> {
  const pdfium = await (options.pdfium?.() ?? ensurePdfium())
  const ocr = (options.ocr ?? ensureOcrEngine)()
  const sharedOptions: ConvertOptions = {
    pdfium,
    ...(password !== undefined ? { password } : {}),
    ...(ocr ? { ocr } : {}),
    ...(options.onProgress ? { onProgress: options.onProgress } : {}),
  }
  return (await converters[format](bytes, sharedOptions)) as Awaited<
    ReturnType<(typeof converters)[F]>
  >
}

/**
 * Password retry loop around a conversion attempt (P23). Runs `convert`
 * without a password first; on PdfLoadError('password-required') asks
 * `promptPassword` (retry=true once a submitted password was rejected) and
 * re-runs until it succeeds, a different error is thrown, or the prompt
 * returns null (user cancelled) → resolves null. Pure state machine, exported
 * separately from the UI so tests can drive it with fakes or the real
 * converter.
 */
export async function convertWithPasswordRetry<T>(
  convert: (password: string | undefined) => Promise<T>,
  promptPassword: (retry: boolean) => Promise<string | null>,
): Promise<T | null> {
  let password: string | undefined
  for (;;) {
    try {
      return await convert(password)
    } catch (err) {
      if (!(err instanceof PdfLoadError) || err.code !== 'password-required') throw err
      const entered = await promptPassword(password !== undefined)
      if (entered === null) return null
      password = entered
    }
  }
}

// Preserve the previous file API (including typed PdfLoadError rejections) for
// existing callers. It shares the in-memory conversion pipeline with both adapters.
function fileConverter<F extends ArchiveFormat>(format: F) {
  return async (
    path: string,
    onProgress?: PdfOfficeConversionOptions['onProgress'],
    password?: string,
  ) => convertOfficeDocument(await readFile(path), format, password, { onProgress })
}

function promptingConverter<F extends ArchiveFormat>(format: F) {
  const convert = fileConverter(format)
  return (
    path: string,
    prompt: (retry: boolean) => Promise<string | null>,
    onProgress?: PdfOfficeConversionOptions['onProgress'],
  ) => convertWithPasswordRetry((password) => convert(path, onProgress, password), prompt)
}

export const convertPdfFileToDocxLocal = fileConverter('docx')
export const convertPdfFileToDocxLocalWithPrompt = promptingConverter('docx')
export const convertPdfFileToPptxLocal = fileConverter('pptx')
export const convertPdfFileToPptxLocalWithPrompt = promptingConverter('pptx')
export const convertPdfFileToXlsxLocal = fileConverter('xlsx')
export const convertPdfFileToXlsxLocalWithPrompt = promptingConverter('xlsx')

/** Convert PDF bytes to Office bytes with a host-provided PDFium/OCR runtime. */
export async function convertPdfOfficeBytes(
  bytes: Uint8Array,
  format: PdfOfficeFormat,
  password?: string,
  options: PdfOfficeConversionOptions = {},
): Promise<PdfOfficeConversionResult> {
  try {
    const converted = await convertOfficeDocument(
      bytes,
      format === 'md' || format === 'html' ? 'docx' : format,
      password,
      options,
    )
    let output =
      'docx' in converted ? converted.docx : 'pptx' in converted ? converted.pptx : converted.xlsx
    if (format === 'md' || format === 'html') {
      const text =
        format === 'md' ? await docxSemanticMarkdown(output) : await docxSemanticHtml(output)
      const content =
        format === 'md'
          ? text.replace(/\n{3,}/g, '\n\n').trimEnd() + '\n'
          : '<!doctype html>\n<html><head><meta charset="utf-8"><title>Converted PDF</title></head>\n<body>\n' +
            text +
            '\n</body></html>\n'
      output = new TextEncoder().encode(content)
    }
    return {
      ok: true,
      format,
      bytes: output,
      pages: converted.pages,
      warnings: converted.warnings,
      pageResults: converted.pageResults,
      scannedDocument: converted.scannedDocument,
    }
  } catch (error) {
    if (error instanceof PdfLoadError) {
      return { ok: false, error: error.message, errorCode: error.code }
    }
    return {
      ok: false,
      error: error instanceof Error ? error.message : String(error),
      errorCode: 'conversion-failed',
    }
  }
}

export function defaultPdfOfficeName(path: string, format: PdfOfficeFormat): string {
  return basename(path).replace(/\.pdf$/i, '') + '.' + format
}
