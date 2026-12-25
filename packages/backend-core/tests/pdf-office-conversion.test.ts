import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { convertPdfOfficeBytes } from '../src/pdf/office-conversion'

const samplePdf = fileURLToPath(
  new URL('../../../apps/pdf/tests/fixtures/plain-sample.pdf', import.meta.url),
)

describe('PDF Office conversion', () => {
  it('produces valid Office archives and readable Markdown/HTML from the same PDF', async () => {
    const input = new Uint8Array(await readFile(samplePdf))
    const formats = ['docx', 'pptx', 'xlsx', 'md', 'html'] as const
    const results = await Promise.all(formats.map((format) => convertPdfOfficeBytes(input, format)))

    for (let index = 0; index < formats.length; index++) {
      const result = results[index]!
      expect(result, formats[index]).toMatchObject({ ok: true, format: formats[index] })
      if (!result.ok) continue
      expect(result.bytes.byteLength, formats[index]).toBeGreaterThan(40)
      if (formats[index] === 'docx' || formats[index] === 'pptx' || formats[index] === 'xlsx') {
        expect(Array.from(result.bytes.subarray(0, 2))).toEqual([0x50, 0x4b])
      } else {
        const text = new TextDecoder().decode(result.bytes)
        expect(text).toContain('Encrypted Edit Probe')
        if (formats[index] === 'html') expect(text).toContain('<!doctype html>')
      }
    }
  }, 30_000)
})
