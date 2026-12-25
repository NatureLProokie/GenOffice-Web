import { MAX_REMOTE_IMAGE_BYTES } from './remote-image'

const EXT_BY_MIME: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/webp': 'webp',
  'image/bmp': 'bmp',
  'image/svg+xml': 'svg',
  'image/avif': 'avif',
  'image/tiff': 'tif',
}
const IMAGE_FILE = /\.(png|jpe?g|gif|webp|bmp|svg|avif|tiff?)$/i

function urlFileName(url: string): string {
  try {
    return decodeURIComponent(new URL(url).pathname).split('/').pop() ?? ''
  } catch {
    return ''
  }
}

export function suggestImageFileName(url: string, mime: string | null | undefined): string {
  const name = urlFileName(url)
  if (name && IMAGE_FILE.test(name)) return name
  const key = (mime ?? '').split(';')[0]!.trim().toLowerCase()
  return `image.${EXT_BY_MIME[key] ?? 'png'}`
}

const MAX_DATA_URL_PAYLOAD_CHARS = Math.ceil((MAX_REMOTE_IMAGE_BYTES * 4) / 3)

export function decodeDataUrl(url: string): { bytes: Buffer; mime: string | null } | null {
  // Keep each semicolon parameter in its own match. A `;[^,]*` alternative
  // makes a URL without a comma trigger exponential backtracking on malformed
  // input, freezing the main process from a short data URL.
  const m = /^data:([^;,]*)((?:;[^;,]*)*),([\s\S]*)$/i.exec(url)
  if (!m) return null
  const mime = m[1] || null
  const payload = m[3] ?? ''
  if (payload.length > MAX_DATA_URL_PAYLOAD_CHARS) return null
  const isBase64 = (m[2] ?? '').split(';').some((param) => param.toLowerCase() === 'base64')
  let decodedPayload = payload
  if (!isBase64) {
    try {
      decodedPayload = decodeURIComponent(payload)
    } catch {
      // Invalid percent-escapes are malformed URLs, not thrown decode errors.
      return null
    }
  }
  const bytes = isBase64 ? Buffer.from(payload, 'base64') : Buffer.from(decodedPayload, 'utf8')
  if (bytes.length > MAX_REMOTE_IMAGE_BYTES) return null
  return { bytes, mime }
}
