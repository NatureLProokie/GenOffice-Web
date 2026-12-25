/** System OCR bridge for PDF pages using the helpers shared with pdf2docx. */
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import {
  createVisionOcrEngine,
  createWindowsOcrEngine,
} from '../../../../packages/pdf2docx/src/ocr-vision'
import type { OcrEngine } from '../../../../packages/pdf2docx/src/ocr'
import type { PdfOcrLine } from './shared/ipc'

let ocrEngine: OcrEngine | null | undefined

export function ensureOcrEngine(): OcrEngine | null {
  if (ocrEngine !== undefined) return ocrEngine
  const resourcesPath = (process as NodeJS.Process & { resourcesPath?: string }).resourcesPath
  const helper = process.platform === 'darwin' ? 'vision-ocr' : 'win-ocr.exe'
  const create = process.platform === 'darwin' ? createVisionOcrEngine : createWindowsOcrEngine
  const moduleDir =
    typeof __dirname === 'string' ? __dirname : dirname(fileURLToPath(import.meta.url))
  const candidates = [
    ...(resourcesPath ? [join(resourcesPath, 'ocr', helper)] : []),
    join(moduleDir, '../../../pdf2docx/ocr-helper', helper), // workspace sources
    join(moduleDir, '../../../packages/pdf2docx/ocr-helper', helper), // standalone bundle
    join(moduleDir, '../../../../packages/pdf2docx/ocr-helper', helper), // Electron main bundle
  ]
  ocrEngine = null
  for (const path of candidates) {
    const engine = create(path)
    if (engine) {
      ocrEngine = engine
      break
    }
  }
  return ocrEngine
}

/** null means no host helper is installed, while [] means recognition failed. */
export function ocrPagePng(pngBase64: string): PdfOcrLine[] | null {
  const engine = ensureOcrEngine()
  if (!engine) return null
  let png: Uint8Array
  try {
    png = Uint8Array.from(Buffer.from(pngBase64, 'base64'))
  } catch {
    return []
  }
  const result = engine(png, { widthPt: 0, heightPt: 0 })
  if (!result) return []
  return result.lines.map((line) => ({
    text: line.text,
    confidence: line.confidence,
    box: [line.box.x0, line.box.y0, line.box.x1, line.box.y1],
    ...(line.chars
      ? {
          chars: line.chars.map((char) => ({
            text: char.text,
            box: [char.box.x0, char.box.y0, char.box.x1, char.box.y1] as [
              number,
              number,
              number,
              number,
            ],
          })),
        }
      : {}),
  }))
}
