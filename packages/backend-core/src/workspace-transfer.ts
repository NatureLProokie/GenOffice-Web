import { randomUUID } from 'node:crypto'
import { createWriteStream } from 'node:fs'
import { link, mkdir, open, realpath, unlink } from 'node:fs/promises'
import { extname, isAbsolute, join, relative, sep } from 'node:path'
import { pipeline } from 'node:stream/promises'
import { isValidRawRenameName } from './rename-validation'

export const UPLOAD_LIMIT = 200 * 1024 * 1024
export class UploadTooLarge extends Error {}

/** Stage outside the editor's file types, then publish without replacing another document. */
export async function importWorkspaceFile(
  directory: string,
  name: string,
  source: AsyncIterable<Uint8Array>,
  signal?: AbortSignal,
): Promise<string> {
  if (!isValidRawRenameName(name) || name.startsWith('.')) throw new Error('Invalid file name')
  await mkdir(directory, { recursive: true })
  const temp = join(directory, '.' + randomUUID() + '.upload')
  const ext = extname(name)
  const stem = name.slice(0, name.length - ext.length)
  async function* chunks() {
    let bytes = 0
    for await (const chunk of source) {
      bytes += chunk.byteLength
      if (bytes > UPLOAD_LIMIT) throw new UploadTooLarge()
      yield chunk
    }
  }
  try {
    await pipeline(chunks(), createWriteStream(temp, { flags: 'wx', mode: 0o600 }), { signal })
    for (let i = 0; i < 10000; ++i) {
      signal?.throwIfAborted()
      const path = join(directory, i ? stem + ' (' + i + ')' + ext : name)
      try {
        await link(temp, path)
        return path
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error
      }
    }
    throw new Error('Too many duplicate file names')
  } finally {
    await unlink(temp).catch(() => {})
  }
}

/** Resolve aliases first: listing a symlink inside the library does not grant its target. */
export async function openWorkspaceDownload(roots: readonly string[], path: string) {
  if (!isAbsolute(path)) return null
  const file = await realpath(path)
  for (const directory of roots) {
    const root = await realpath(directory).catch(() => null)
    if (!root) continue
    const child = relative(root, file)
    if (!child || isAbsolute(child) || child.split(sep).some(part => part.startsWith('.'))) continue
    const handle = await open(file, 'r')
    const info = await handle.stat().catch(() => null)
    if (info?.isFile()) return handle
    await handle.close()
  }
  return null
}
