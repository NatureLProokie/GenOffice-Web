import assert from 'node:assert/strict'
import { unzipSync } from 'fflate'

export const altChunkHtml = `
  <!doctype html><html><head><meta charset="windows-1252"></head><body>
  <table style="width:160px;table-layout:fixed;border-collapse:collapse" border="1">
    <tr><td>共享表格</td><td>Alpha</td></tr><tr><td>Beta</td><td>Gamma</td></tr>
  </table></body></html>`

export const exportHtml = `
  <!doctype html><html><head><meta charset="utf-8"></head><body>
  <h1>Shared HTML export</h1><p><img src="shared-image.svg" width="64" height="40" alt="Shared image"></p>
  </body></html>`

export const exportImage = `
  <svg xmlns="http://www.w3.org/2000/svg" width="64" height="40" viewBox="0 0 64 40">
    <rect width="64" height="40" fill="#e63946"/><circle cx="31" cy="20" r="12" fill="#457b9d"/>
  </svg>`

function unpack(bytes) {
  const zip = unzipSync(Uint8Array.from(bytes))
  assert(zip['word/document.xml'], 'DOCX is missing word/document.xml')
  return { zip, xml: Buffer.from(zip['word/document.xml']).toString('utf8') }
}

export function checkAltChunk(bytes) {
  const { xml } = unpack(bytes)
  assert.match(xml, /共享表格/)
  const width = Number(xml.match(/<w:tblW\b[^>]*\bw:w="(\d+)"/)?.[1])
  assert(width >= 2200 && width <= 2600, 'The 160 CSS px table should remain about 2400 twips, got ' + width)
}

export function checkHtmlExport(bytes) {
  const { zip, xml } = unpack(bytes)
  assert.match(xml, /Shared HTML export/)
  assert.match(xml, /<a:blip\b[^>]*\br:embed=/)
  assert(Object.keys(zip).some((path) => path.startsWith('word/media/') && zip[path].length > 0),
    'The HTML document’s relative image was not embedded in the DOCX')
}
