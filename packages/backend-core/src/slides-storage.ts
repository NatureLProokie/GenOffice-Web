import { createHash, randomUUID } from 'node:crypto'
import { mkdir, readFile, rename, rm, stat } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import type { ApiContext } from '@genoffice/api-contract'
import { recoveryCopyDiskNewer } from '@genoffice/electron-utils/recovery-copy'
import { commitSaved, savePptxToFile, type OpenedPptx } from '@genoffice/pptx-engine'
import { atomicWriteVia } from './atomic-write'
import { uniquePathIn } from './file-name'
import { tm } from './slides-messages'
import type { SlidesSession } from './slides-runtime-service'

/** Serialise saves and recovery snapshots of the same deck. The engine tracks one
 * save snapshot per opened package, including while the ZIP stream is running. */
const writes = new WeakMap<OpenedPptx, Promise<void>>()

export async function writeDeckFile(session: SlidesSession, filePath: string, recovery = false): Promise<void> {
  const { opened } = session
  const write = async () => {
    await mkdir(dirname(filePath), { recursive: true })
    const revision = session.metaRev
    const lastEdit = session.undoStack.at(-1)
    await atomicWriteVia(filePath, (tmp) => savePptxToFile(opened, tmp))
    if (recovery || session.opened !== opened) return
    commitSaved(opened)
    if (revision === session.metaRev && lastEdit === session.undoStack.at(-1)) {
      session.dirty = false
      session.metaDirty = false
    }
  }
  const previous = writes.get(opened) ?? Promise.resolve()
  const current = previous.then(write, write)
  writes.set(opened, current)
  try {
    await current
  } finally {
    if (writes.get(opened) === current) writes.delete(opened)
  }
}

export function slidesRecoveryPath(userDataDir: string, filePath: string): string {
  const name = createHash('sha1').update(filePath).digest('hex').slice(0, 16)
  return join(userDataDir, 'slides-autosave', name + '.pptx')
}

/** Fallback draft filename: <untitled label>-YYYYMMDD-HHmmss.pptx */
export function newDraftFilename(): string {
  const d = new Date()
  const pad = (n: number, w = 2) => String(n).padStart(w, '0')
  const date = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`
  const time = `${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`
  return `${tm('untitledDraft')}-${date}-${time}.pptx`
}


export class SlidesRecovery {
  private readonly drafts = new WeakMap<SlidesSession, string>()
  private readonly backoff = new WeakMap<SlidesSession, number>()
  private readonly saving = new WeakMap<SlidesSession, Promise<void>>()

  constructor(private readonly userDataDir: string, private readonly defaultSaveDir: () => string) {}

  async read(path: string, context: ApiContext): Promise<{ bytes: Uint8Array; recovered?: boolean }> {
    const original = await readFile(path)
    const { dialog } = context
    if (!dialog) return { bytes: original }
    const asPath = slidesRecoveryPath(this.userDataDir, path)
    let diskNewer: boolean
    try {
      const [copy, current] = await Promise.all([stat(asPath), stat(path)])
      diskNewer = recoveryCopyDiskNewer(copy.mtimeMs, current.mtimeMs)
    } catch {
      return { bytes: original }
    }
    const { response } = await dialog.showMessageBox({
      type: 'question',
      buttons: [tm('autosaveRestore'), tm('autosaveDiscard')],
      defaultId: 0,
      cancelId: 1,
      message: tm('autosaveFoundTitle'),
      detail: diskNewer ? tm('autosaveFoundBody') + '\n\n' + tm('autosaveDiskNewer') : tm('autosaveFoundBody'),
    })
    if (context.signal?.aborted) throw new Error('Presentation open canceled')
    if (response === 0) return { bytes: await readFile(asPath), recovered: true }
    if (response === 1) await rm(asPath, { force: true })
    return { bytes: original }
  }

  async snapshot(session: SlidesSession): Promise<void> {
    if (this.saving.has(session) || session.masterEdit) return
    const skip = this.backoff.get(session) ?? 0
    if (skip > 0) {
      this.backoff.set(session, skip - 1)
      return
    }
    let target: string
    if (session.path) {
      target = slidesRecoveryPath(this.userDataDir, session.path)
    } else {
      target = this.drafts.get(session) ?? uniquePathIn(this.defaultSaveDir(), newDraftFilename().replace('.pptx', '-' + randomUUID().slice(0, 8) + '.pptx'))
      this.drafts.set(session, target)
    }
    const write = writeDeckFile(session, target, true)
    this.saving.set(session, write)
    try {
      await write
    } catch (error) {
      this.backoff.set(session, 10)
      console.warn('[slides] Recovery save failed, retrying in five minutes', error)
    } finally {
      this.saving.delete(session)
    }
  }

  async discard(session: SlidesSession, oldPath?: string): Promise<void> {
    const draft = this.drafts.get(session)
    this.drafts.delete(session)
    this.backoff.delete(session)
    await this.saving.get(session)?.catch(() => {})
    const paths = new Set<string>()
    if (session.path) paths.add(slidesRecoveryPath(this.userDataDir, session.path))
    if (oldPath) paths.add(slidesRecoveryPath(this.userDataDir, oldPath))
    if (draft && draft !== session.path) paths.add(draft)
    await Promise.all([...paths].map(path => rm(path, { force: true }).catch(() => {})))
  }

  async moved(session: SlidesSession, from: string, to: string): Promise<void> {
    await this.saving.get(session)?.catch(() => {})
    await rename(slidesRecoveryPath(this.userDataDir, from), slidesRecoveryPath(this.userDataDir, to)).catch(() => {})
  }
}
