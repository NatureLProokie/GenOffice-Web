import type { BackendCore } from './core'
import { readLazyMedia } from './docx-lazy-media'

export const MAX_COPY_IMAGE_META_CHARS = 256 * 1024
export const MAX_COPY_IMAGE_DATA_URL = 64 * 1024 * 1024

export function validCopyImageDataUrl(value: unknown): value is string {
  return (
    typeof value === 'string' &&
    value.length <= MAX_COPY_IMAGE_DATA_URL &&
    (!value.startsWith('data:') || /^data:image\/(png|jpe?g|gif|webp|bmp);/i.test(value))
  )
}

export function copyImageDisplaySize(meta: unknown): { width?: number; height?: number } {
  if (typeof meta !== 'string' || meta.length > MAX_COPY_IMAGE_META_CHARS) return {}
  try {
    const parsed = JSON.parse(meta)
    if (!parsed || typeof parsed !== 'object') return {}
    const out: { width?: number; height?: number } = {}
    for (const [source, target] of [
      ['imageWidthPx', 'width'],
      ['imageHeightPx', 'height'],
    ] as const) {
      const value = parsed[source]
      if (typeof value === 'number' && Number.isFinite(value) && value > 0)
        out[target] = Math.min(Math.round(value), 100000)
    }
    return out
  } catch {
    return {}
  }
}

export async function prepareImageCopy(
  raw: unknown,
): Promise<{ dataBase64: string; mime: string; html: string } | null> {
  if (!Array.isArray(raw)) return null
  const [source, meta] = raw
  if (!validCopyImageDataUrl(source)) return null
  let bytes: Buffer
  let mime: string
  let htmlSrc = source
  if (source.startsWith('data:')) {
    const match = /^data:(image\/(?:png|jpe?g|gif|webp|bmp));base64,([A-Za-z0-9+/=]+)$/i.exec(
      source,
    )
    if (!match) return null
    mime = match[1]!.toLowerCase()
    bytes = Buffer.from(match[2]!, 'base64')
  } else {
    const media = await readLazyMedia(source).catch(() => null)
    if (!media || !/^image\/(png|jpe?g|gif|webp|bmp)$/i.test(media.mime)) return null
    bytes = media.body
    mime = media.mime
    htmlSrc = 'data:' + media.mime + ';base64,' + bytes.toString('base64')
  }
  if (!bytes.length) return null
  const size = copyImageDisplaySize(meta)
  let attributes = ''
  if (size.width !== undefined) attributes += ' width="' + size.width + '"'
  if (size.height !== undefined) attributes += ' height="' + size.height + '"'
  if (typeof meta === 'string' && meta.length <= MAX_COPY_IMAGE_META_CHARS) {
    try {
      JSON.parse(meta)
      const escaped = meta.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
      attributes += ' data-image-meta="' + escaped + '"'
    } catch {
      /* Keep the bitmap when metadata is malformed. */
    }
  }
  return {
    dataBase64: bytes.toString('base64'),
    mime,
    html: '<img src="' + htmlSrc + '"' + attributes + '>',
  }
}

export function registerDocsImageCopyService(core: BackendCore): void {
  core.register('docs:prepare-image-copy', prepareImageCopy)
  core.register('docs:copy-image-to-clipboard', async (raw, context) => {
    if (!context.writeClipboardImage) return false
    const image = await prepareImageCopy(raw)
    return image ? context.writeClipboardImage(image) : false
  })
}
