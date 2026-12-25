import { describe, expect, it } from 'vitest'
import { BackendCore } from '../src/core'
import { registerDocsImageCopyService } from '../src/docs-image-copy'

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/lWQAAAAASUVORK5CYII='

describe('Docs image copy service', () => {
  it('prepares a raster payload and keeps bounded display metadata', async () => {
    const core = new BackendCore()
    registerDocsImageCopyService(core)
    const prepared = (await core.invoke('docs:prepare-image-copy', [
      `data:image/png;base64,${PNG}`,
      JSON.stringify({ imageWidthPx: 200, imageHeightPx: 90 }),
    ])) as { dataBase64: string; mime: string; html: string }
    expect(prepared.dataBase64.length).toBeGreaterThan(20)
    expect(prepared.mime).toBe('image/png')
    expect(prepared.html).toContain('width="200"')
    expect(prepared.html).toContain('height="90"')
  })

  it('rejects active data URLs and delegates clipboard writes to the host', async () => {
    const core = new BackendCore()
    registerDocsImageCopyService(core)
    expect(
      await core.invoke('docs:prepare-image-copy', ['data:image/svg+xml;base64,AAAA']),
    ).toBeNull()
    let written = false
    const result = await core.invoke(
      'docs:copy-image-to-clipboard',
      [`data:image/png;base64,${PNG}`],
      {
        transport: 'electron',
        writeClipboardImage: ({ mime, html }) => {
          written = mime === 'image/png' && html.includes('<img')
          return written
        },
      },
    )
    expect(result).toBe(true)
    expect(written).toBe(true)
  })
})
