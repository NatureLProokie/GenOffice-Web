export interface BoardPicture {
  dataUrl: string
  base64: string
  width: number
  height: number
}

const PREFIX = 'data:image/png;base64,'
const PNG_SIGNATURE = '\x89PNG\r\n\x1a\n'
export const MAX_PICTURE_SIDE = 4096
export const MAX_PICTURE_BASE64_CHARS = 64 * 1024 * 1024

const side = (value: unknown): value is number =>
  Number.isInteger(value) && (value as number) >= 1 && (value as number) <= MAX_PICTURE_SIDE

export function parseBoardPicture(dataUrl: unknown, width: unknown, height: unknown): BoardPicture {
  const invalid = new Error('Invalid board picture.')
  if (typeof dataUrl !== 'string' || !dataUrl.startsWith(PREFIX)) throw invalid
  if (dataUrl.length > PREFIX.length + MAX_PICTURE_BASE64_CHARS) throw invalid
  if (!side(width) || !side(height)) throw invalid
  const base64 = dataUrl.slice(PREFIX.length)
  if (base64.length % 4 !== 0 || !/^[A-Za-z0-9+/]+={0,2}$/.test(base64)) throw invalid
  const head = atob(base64.slice(0, 32))
  const bytes = new DataView(Uint8Array.from(head, (ch) => ch.charCodeAt(0)).buffer)
  if (
    head.length < 24 ||
    !head.startsWith(PNG_SIGNATURE) ||
    head.slice(12, 16) !== 'IHDR' ||
    bytes.getUint32(16) !== width ||
    bytes.getUint32(20) !== height
  ) {
    throw invalid
  }
  return { dataUrl, base64, width, height }
}
