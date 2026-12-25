import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { convertPdfOfficeBytes } from '../src/pdf/office-conversion'

const fixture = new URL('../../pdf2docx/tests/fixtures/invoice-text-merge.pdf', import.meta.url)

it.each(['docx', 'pptx', 'xlsx'] as const)(
  'converts PDF bytes to a valid %s with the shared Node service',
  async (format) => {
    const bytes = new Uint8Array(await readFile(fixture))
    const result = await convertPdfOfficeBytes(bytes, format)
    expect(result.ok).toBe(true)
    if (!result.ok) return
    expect(result.format).toBe(format)
    expect(result.pages).toBeGreaterThan(0)
    expect(result.bytes.subarray(0, 2)).toEqual(new Uint8Array([0x50, 0x4b]))
  },
  30_000,
)

it.each(['md', 'html'] as const)(
  'converts PDF bytes to readable %s through the shared Node service',
  async (format) => {
    const bytes = new Uint8Array(await readFile(fixture))
    const result = await convertPdfOfficeBytes(bytes, format)
    expect(result.ok).toBe(true)
    if (!result.ok) return
    const text = new TextDecoder().decode(result.bytes)
    expect(result.format).toBe(format)
    expect(result.pages).toBeGreaterThan(0)
    expect(text).toContain('统一发票监制')
    if (format === 'html') expect(text).toContain('<!doctype html>')
    if (format === 'html') expect(text).toMatch(/<p[ >]/)
    if (format === 'md') expect(text).not.toContain('<!doctype html>')
  },
  30_000,
)
