import { PDFDocument } from 'pdf-lib'
import { mkdir } from 'node:fs/promises'
import { atomicCreateFile } from '../atomic-write'
import { uniqueGeneratedPdfPath } from './generated-output'

/** A4 portrait in PDF points */
const A4_SIZE: [number, number] = [595.28, 841.89]

/**
 * Minimal single-page blank PDF backing the shell's "New PDF" entry — the PDF
 * module has no in-memory blank mode, so the file must exist before it opens
 * (same pattern as the blank workbook in sheets).
 */
export async function blankPdfBuffer(): Promise<Buffer> {
  const doc = await PDFDocument.create()
  doc.addPage(A4_SIZE)
  return Buffer.from(await doc.save())
}

/** Create a new backing file without replacing another document, including concurrent creations. */
export async function createBlankPdfFile(
  directory: string,
  suggestedName: string,
): Promise<string> {
  const bytes = await blankPdfBuffer()
  await mkdir(directory, { recursive: true })
  for (;;) {
    const path = uniqueGeneratedPdfPath(directory, suggestedName)
    try {
      await atomicCreateFile(path, bytes)
      return path
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error
    }
  }
}
