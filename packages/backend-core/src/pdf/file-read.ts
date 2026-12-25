import { open } from 'node:fs/promises'
import { ApiError } from '@genoffice/api-contract'
import { PDF_READ_CHUNK_BYTES } from './shared/ipc'

/** The caller must authorize the path before reading. Offsets are never coerced. */
export async function readPdfFileChunk(path: string, start: unknown, end: unknown) {
  if (
    typeof start !== 'number' ||
    typeof end !== 'number' ||
    !Number.isSafeInteger(start) ||
    !Number.isSafeInteger(end) ||
    start < 0 ||
    end < start ||
    end - start > PDF_READ_CHUNK_BYTES
  ) {
    throw new ApiError('invalid-argument', 'Invalid PDF chunk range.')
  }
  const file = await open(path, 'r')
  try {
    const buffer = Buffer.alloc(end - start)
    const { bytesRead } = await file.read(buffer, 0, buffer.length, start)
    const info = await file.stat()
    return {
      data: new Uint8Array(buffer.subarray(0, bytesRead)),
      fileSize: info.size,
      mtimeMs: info.mtimeMs,
    }
  } finally {
    await file.close()
  }
}
