/// Combine rendered PDF chunks in order. Kept in backend-core so both desktop
/// and Node export paths use the same page assembly behavior.
export async function joinPdfs(parts: readonly Uint8Array[]): Promise<Buffer> {
  const { PDFDocument } = await import('pdf-lib')
  const joined = await PDFDocument.create()
  for (const part of parts) {
    const source = await PDFDocument.load(part)
    for (const page of await joined.copyPages(source, source.getPageIndices())) {
      joined.addPage(page)
    }
  }
  return Buffer.from(await joined.save())
}
