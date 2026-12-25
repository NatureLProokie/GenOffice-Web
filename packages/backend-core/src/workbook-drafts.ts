import { createHash } from 'node:crypto'
import { existsSync, readFileSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, rename, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, basename } from 'node:path'
import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import { atomicCreateFile, atomicWriteFile } from './atomic-write'
import { uniquePathIn } from './file-name'

export function recoveryPathFor(userDataDir: string, workbookPath: string): string {
  const digest = createHash('sha1').update(workbookPath).digest('hex').slice(0, 16)
  return join(userDataDir, 'sheets-autosave', `${digest}.xlsx`)
}

function recoveryIndexPath(userDataDir: string): string {
  return join(userDataDir, 'sheets-autosave', 'unsaved-new.json')
}

export async function readRecoveryIndex(userDataDir: string): Promise<string[]> {
  try {
    const value: unknown = JSON.parse(await readFile(recoveryIndexPath(userDataDir), 'utf8'))
    return Array.isArray(value)
      ? value.filter((entry): entry is string => typeof entry === 'string')
      : []
  } catch {
    return []
  }
}

async function writeRecoveryIndex(userDataDir: string, paths: string[]): Promise<void> {
  const uniquePaths = [...new Set(paths)]
  await mkdir(join(userDataDir, 'sheets-autosave'), { recursive: true })
  await atomicWriteFile(recoveryIndexPath(userDataDir), Buffer.from(JSON.stringify(uniquePaths)))
}

export async function forgetRecovery(userDataDir: string, workbookPath: string): Promise<void> {
  await rm(recoveryPathFor(userDataDir, workbookPath), { force: true }).catch(() => {})
}

async function forgetUnsavedNewRecovery(userDataDir: string, suggestSaveAs: string): Promise<void> {
  await forgetRecovery(userDataDir, suggestSaveAs)
  const paths = await readRecoveryIndex(userDataDir)
  if (paths.includes(suggestSaveAs)) {
    await writeRecoveryIndex(
      userDataDir,
      paths.filter((path) => path !== suggestSaveAs),
    )
  }
}

async function rememberUnsavedNewRecovery(
  userDataDir: string,
  suggestSaveAs: string,
): Promise<void> {
  const paths = await readRecoveryIndex(userDataDir)
  if (!paths.includes(suggestSaveAs))
    await writeRecoveryIndex(userDataDir, [...paths, suggestSaveAs])
}

async function retargetUnsavedNewRecovery(
  userDataDir: string,
  from: string,
  to: string,
): Promise<boolean> {
  const paths = await readRecoveryIndex(userDataDir)
  const oldRecoveryPath = recoveryPathFor(userDataDir, from)
  if (
    !paths.includes(from) ||
    !(await stat(oldRecoveryPath)
      .then((entry) => entry.isFile())
      .catch(() => false))
  ) {
    return true
  }
  const newRecoveryPath = recoveryPathFor(userDataDir, to)
  if (
    await stat(newRecoveryPath)
      .then(() => true)
      .catch(() => false)
  )
    return false
  try {
    await rename(oldRecoveryPath, newRecoveryPath)
  } catch {
    return false
  }
  try {
    await writeRecoveryIndex(userDataDir, [...paths.filter((path) => path !== from), to])
    return true
  } catch {
    await rename(newRecoveryPath, oldRecoveryPath).catch(() => {})
    return false
  }
}

// Reserve the proposed Save As name before creating the backing file. All tabs
// of one server share a ledger, including tabs still waiting for the sidecar.
export function createWorkbookDrafts(userDataDir: string, inUse: (path: string) => boolean) {
  const pending = new Map<string, { tempDir: string; suggestSaveAs: string }>()
  const reserved = new Set<string>()
  const untitled = new Set<string>()
  let tail = Promise.resolve()
  function serial<T>(operation: () => Promise<T>) {
    const next = tail.then(operation)
    tail = next.then(
      () => {},
      () => {},
    )
    return next
  }
  const pendingRecoveries = (): string[] => {
    try {
      const value: unknown = JSON.parse(readFileSync(recoveryIndexPath(userDataDir), 'utf8'))
      if (Array.isArray(value))
        return [
          ...new Set(
            value.filter(
              (p): p is string =>
                typeof p === 'string' && existsSync(recoveryPathFor(userDataDir, p)),
            ),
          ),
        ]
    } catch {
      /* Empty or missing index on first launch. */
    }
    return []
  }
  const taken = (path: string) =>
    reserved.has(path) || inUse(path) || pendingRecoveries().includes(path)
  const release = (path: string) => {
    const entry = pending.get(path)
    if (entry) reserved.delete(entry.suggestSaveAs)
    pending.delete(path)
    return entry
  }
  const discard = async (path: string) => {
    const entry = release(path)
    if (!entry) return
    untitled.delete(path)
    await rm(entry.tempDir, { recursive: true, force: true })
  }
  return {
    pendingRecoveries,
    taken,
    discard,
    lookup: (path: string) => pending.get(path) ?? null,
    opened: release,
    isUntitled: (path: string) => untitled.has(path),
    forgetName: (path: string) => untitled.delete(path),
    moved(from: string, to: string) {
      const stem = (path: string) => basename(path).replace(/ \(\d+\)(?=\.[^.]+$)/, '')
      if (untitled.delete(from) && stem(from) === stem(to)) untitled.add(to)
    },
    forget: (path: string) => serial(() => forgetUnsavedNewRecovery(userDataDir, path)),
    remember: (path: string) => serial(() => rememberUnsavedNewRecovery(userDataDir, path)),
    retarget: (from: string, to: string) =>
      serial(() => retargetUnsavedNewRecovery(userDataDir, from, to)),
    async create(directory: string, title: string, recoverAs?: string, visible = false) {
      if (
        recoverAs &&
        (!pendingRecoveries().includes(recoverAs) || reserved.has(recoverAs) || inUse(recoverAs))
      )
        throw new Error('This workbook recovery is unavailable.')
      let suggestion = recoverAs ?? uniquePathIn(directory, title + '.xlsx')
      for (let i = 2; !recoverAs && taken(suggestion); i++)
        suggestion = uniquePathIn(directory, title + ' ' + i + '.xlsx')
      reserved.add(suggestion)
      let tempDir: string | undefined
      let retained = false
      try {
        const bytes = await blankXlsxBuffer()
        if (!visible) {
          try {
            const root = join(tmpdir(), 'genoffice-imports')
            await mkdir(root, { recursive: true })
            tempDir = await mkdtemp(join(root, 'draft-'))
            const path = join(tempDir, basename(suggestion))
            await atomicWriteFile(path, bytes)
            pending.set(path, { tempDir, suggestSaveAs: suggestion })
            untitled.add(path)
            retained = true
            return { path, temporary: true }
          } catch (error) {
            if (tempDir) await rm(tempDir, { recursive: true, force: true }).catch(() => {})
            if (recoverAs) throw error
          }
        }
        // Persistent workbook for an automation tab or fallback if temp storage failed.
        await mkdir(directory, { recursive: true })
        await atomicCreateFile(suggestion, bytes)
        if (!visible) untitled.add(suggestion)
        return { path: suggestion, temporary: false }
      } finally {
        if (!retained) reserved.delete(suggestion)
      }
    },
    async close() {
      await tail
      await Promise.all([...pending.keys()].map(discard))
    },
  }
}
