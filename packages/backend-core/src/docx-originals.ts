import { mkdir, readdir, stat, unlink } from 'node:fs/promises'
import { join } from 'node:path'
import { atomicWriteFile } from './atomic-write'

const ORIGINALS_MAX_BYTES = 500 * 1024 * 1024
let pruneRunning = false

/** Keep one content-addressed source copy for comparison and recovery workflows. */
export async function archiveOriginalDocument(
  filePath: string,
  hash: string,
  size: number,
  userDataDir: string,
  bytes: Uint8Array,
): Promise<void> {
  if (size > ORIGINALS_MAX_BYTES) return
  const dir = join(userDataDir, 'originals')
  try {
    await mkdir(dir, { recursive: true })
    await atomicWriteFile(join(dir, `${hash}.docx`), bytes)
  } catch (error) {
    // The archive is a safety copy, so a full or read-only profile cannot fail an open.
    console.warn(`[backend] original archive write failed for ${filePath}:`, error)
    return
  }
  void pruneOriginalDocuments(dir)
}

async function pruneOriginalDocuments(dir: string): Promise<void> {
  if (pruneRunning) return
  pruneRunning = true
  try {
    const files: Array<{ path: string; size: number; mtimeMs: number }> = []
    for (const name of await readdir(dir)) {
      try {
        const filePath = join(dir, name)
        const info = await stat(filePath)
        if (info.isFile()) {
          files.push({ path: filePath, size: info.size, mtimeMs: info.mtimeMs })
        }
      } catch {
        // The archive can be pruned by another open while this pass is running.
      }
    }
    let total = files.reduce((sum, file) => sum + file.size, 0)
    files.sort((left, right) => left.mtimeMs - right.mtimeMs)
    for (const file of files) {
      if (total <= ORIGINALS_MAX_BYTES) break
      try {
        await unlink(file.path)
        total -= file.size
      } catch {
        // Another prune may already have removed it.
      }
    }
  } catch {
    // Retry on the next archive if the directory cannot be enumerated.
  } finally {
    pruneRunning = false
  }
}
