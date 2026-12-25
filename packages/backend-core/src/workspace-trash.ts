import { randomUUID } from 'node:crypto'
import { lstat, mkdir, readFile, readdir, realpath, rename, unlink, writeFile } from 'node:fs/promises'
import { basename, dirname, isAbsolute, join, resolve } from 'node:path'
import type { ApiDialogContext } from '@genoffice/api-contract'
import { isInsideRoot, uniqueNameIn } from './folder-tree'

interface Receipt {
  original: string
  container: string
  time: number
}

/** Move rather than copy: a user's document root may be a separate volume. */
export function createWorkspaceTrash(userDataDir: string, roots: () => string[]) {
  const index = join(userDataDir, '.trash-index')
  const parked = (container: string, id: string) => join(container, '.genoffice-trash-' + id)

  async function put(source: string, original = source): Promise<void> {
    const parent = await realpath(dirname(source))
    const path = join(parent, basename(source))
    const info = await lstat(path)
    if (info.isSymbolicLink() || isInsideRoot(path, userDataDir)) throw new Error('Invalid trash target')
    const id = randomUUID()
    const root = roots().find(r => isInsideRoot(r, parent))
    const container = root ? await realpath(root) : parent
    await mkdir(index, { recursive: true, mode: 0o700 })
    const receipt = join(index, id)
    const record: Receipt = { original: join(parent, basename(original)), container, time: Date.now() }
    await writeFile(receipt, JSON.stringify(record), { flag: 'wx', mode: 0o600 })
    try {
      await rename(path, parked(container, id))
    } catch (error) {
      await unlink(receipt).catch(() => {})
      throw error
    }
  }

  async function entries() {
    const ids = await readdir(index).catch((err: NodeJS.ErrnoException) => {
      if (err.code === 'ENOENT') return []
      throw err
    })
    const results: (Receipt & {id: string})[] = []
    for (const id of ids) {
      if (!/^[0-9a-f-]{36}$/.test(id)) continue
      try {
        const { original, container, time } = JSON.parse(await readFile(join(index, id), 'utf8')) as Receipt
        if (!isAbsolute(original) || !isAbsolute(container) || !Number.isFinite(time)) continue
        if (!isInsideRoot(container, original) || (await lstat(parked(container, id))).isSymbolicLink()) continue
        results.push({ id, original, container, time })
      } catch {
        // A disconnected volume or a damaged receipt must not hide other entries.
      }
    }
    return results.sort((a, b) => b.time - a.time)
  }

  async function open(dialog: ApiDialogContext): Promise<void> {
    const items = await entries()
    if (!items.length) {
      await dialog.showMessageBox({ message: 'Trash is empty.' })
      return
    }
    let i = 0
    for (;;) {
      const { id, original, time, container } = items[i]
      const { response } = await dialog.showMessageBox({
        message: 'Trash (' + (i + 1) + '/' + items.length + ')',
        detail: original + '\n' + new Date(time).toLocaleString(),
        buttons: items.length > 1 ? ['Close', 'Next', 'Restore'] : ['Close', 'Restore'],
        cancelId: 0,
      })
      if (response === 0) return
      if (response === 1 && items.length > 1) {
        i = (i + 1) % items.length
        continue
      }
      if (response !== (items.length > 1 ? 2 : 1)) return
      try {
        const parent = dirname(original)
        if (await realpath(container) !== resolve(container) || !isInsideRoot(container, parent)) throw new Error('The original location is unavailable.')
        await mkdir(parent, { recursive: true })
        const source = parked(container, id)
        const info = await lstat(source)
        if (info.isSymbolicLink()) throw new Error('The item has changed.')
        const target = join(parent, uniqueNameIn(parent, basename(original), info.isDirectory()))
        await rename(source, target)
        await unlink(join(index, id)).catch(() => {})
        return
      } catch (error) {
        await dialog.showMessageBox({ type: 'error', message: 'Could not restore item', detail: String(error) })
        return
      }
    }
  }
  return { put, open }
}
