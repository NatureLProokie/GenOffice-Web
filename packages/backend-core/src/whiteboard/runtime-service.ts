import { randomUUID } from 'node:crypto'
import { mkdir, open, realpath, rename, rm, stat } from 'node:fs/promises'
import { basename, dirname, extname, join } from 'node:path'
import { recoveryCopyDiskNewer } from '@genoffice/electron-utils/recovery-copy'
import { safeExternalUrl } from '@genoffice/electron-utils/safe-external-url'
import { normalizeLang, type Lang } from '@genoffice/i18n'
import { z } from 'zod'
import { VsdxError, readVsdx, writeVsdx } from '@genoffice/vsdx-reader'
import {
  WHITEBOARD_CHANNELS as ipc,
  type CopiedObjects,
  type InsertTarget,
  type Theme,
} from './api'
import {
  BOARD_EXTENSION,
  MAX_BOARD_BYTES,
  blankBoard,
  boardSchema,
  encodeBoard,
  shapeSchema,
  type Board,
  type Shape,
} from './board'
import { externalOpsResult, type ExternalOpsResult } from './external-ops'
import { MAX_VISIO_BYTES, VISIO_RE, type VisioNote } from './visio'
import { parseBoardPicture, type BoardPicture } from './board-picture'
import { boardToVisio } from './board-to-visio'
import { tMain, type MainStringKey } from './i18n/strings-main'
import { draftPathIn, fileNameOf, readRecovery, recoveryPathFor } from './recovery'
import { visioToBoard } from './visio-to-board'

import type { ApiContext, ApiDialogContext } from '@genoffice/api-contract'
import type { BackendCore } from '../core'
import { atomicWriteFile } from '../atomic-write'
import { rendererStateKey } from '../renderer-state-key'
import { pdfPageHtml } from './pdf-page'

export interface WhiteboardRuntimeOptions {
  defaultSaveDir(): string
  recoveryDir?(): string
  language(): string
  theme(): Theme
  aiModelSettings?: boolean
  exportPdf?(html: string, width: number, height: number): Promise<Uint8Array>
  copyPicture?(context: ApiContext, picture: BoardPicture): void | Promise<void>
  insertPicture?(context: ApiContext, target: InsertTarget, picture: BoardPicture): Promise<void>
  openExternal?(url: string): void | Promise<void>
  saved?(context: ApiContext, filePath: string): void
}

interface WhiteboardClient {
  id: string
  context: ApiContext
  closed: boolean
  isDestroyed(): boolean
  send(channel: string, payload?: unknown): void
}

interface Session {
  wc: WhiteboardClient
  path?: string
  // the Visio drawing an unsaved import came from; never written
  source?: string
  notes?: VisioNote[]
  folder?: string
  board: Board
  // renderer-assigned number of `board`, and of the board last written to disk
  revision: number
  savedRevision: number
  loaded: Promise<void>
  modified?: number
  saving?: Promise<boolean>
  // set once the file is read and any recovery prompt answered
  ready?: boolean
  // its tab is gone
  closed?: boolean
  // being closed: from the request until the answer about its changes is acted on
  asking?: boolean
  // a save nobody asked for, on its way
  auto?: Promise<boolean>
  // the board last written as a recovery copy, and the one whose copy was thrown away
  copied?: Board
  dropped?: Board
  // how many times its changes were given up
  drops?: number
  // where the unsaved state of `path` is kept, and of a board that has no file yet
  copy?: string
  draft?: string
}

export function createWhiteboardRuntimeService(options: WhiteboardRuntimeOptions) {
  let workspace: BackendCore['paths'] | undefined
  const sessions = new Map<string, Session>()
  const pendingOps = new Map<string, (result: ExternalOpsResult) => void>()
  // the editor refuses a request past its deadline; the gap leaves an apply started just before it time to answer
  const OPS_DEADLINE_MS = 8_000
  const OPS_TIMEOUT_MS = 10_000
  // what was last copied on any board, and the board it was copied on
  let copied: { shapes: Shape[]; picked: string[]; from: string } | undefined
  const copiedShapes = z.array(shapeSchema).min(1).max(5000)
  const copiedPicks = z.array(z.string().max(100)).max(5000)
  const savingPaths = new Set<string>()
  const RECOVERY_INTERVAL_MS = 30_000

  const currentLang = (): Lang => normalizeLang(options.language())
  const tm = (key: MainStringKey) => tMain(currentLang(), key)

  async function readWhole(
    path: string,
    limit: number,
    tooLarge: MainStringKey,
  ): Promise<{ bytes: Buffer; modified: number }> {
    const file = await open(path, 'r')
    try {
      const details = await file.stat()
      if (!details.isFile() || details.size > limit) throw new Error(tm(tooLarge))
      const bytes = Buffer.alloc(details.size)
      const { bytesRead } = await file.read(bytes, 0, bytes.length, 0)
      if (bytesRead !== details.size || (await file.stat()).mtimeMs !== details.mtimeMs) {
        throw new Error(tm('errChangedWhileOpening'))
      }
      return { bytes, modified: details.mtimeMs }
    } finally {
      await file.close()
    }
  }

  async function loadFile(session: Session, path: string): Promise<void> {
    // settled before the file is read, so a rename from here on finds the copy to move
    session.copy = await copyOf(path)
    const { bytes, modified } = await readWhole(path, MAX_BOARD_BYTES, 'errFileSize')
    session.board = boardSchema.parse(JSON.parse(bytes.toString('utf8')))
    session.modified = modified
    await offerRecovery(session, session.copy)
  }

  // One copy per file, however its path is spelled.
  async function copyOf(path: string): Promise<string> {
    // a file that is not there yet is still told apart by the folder it will be in
    const real = await realpath(path).catch(() =>
      realpath(dirname(path)).then(
        (folder) => join(folder, basename(path)),
        () => path,
      ),
    )
    return recoveryPathFor(
      options.recoveryDir?.() ?? join(options.defaultSaveDir(), '.whiteboard-autosave'),
      process.platform === 'win32' ? real.toLowerCase() : real,
    )
  }
  const isDirty = (session: Session) => session.revision !== session.savedRevision

  // By what it holds: the editor may send the same board again as a new object.
  const givenUp = (session: Session, board: Board): boolean =>
    !!session.dropped &&
    (board === session.dropped || JSON.stringify(board) === JSON.stringify(session.dropped))

  async function sameFile(one: string, other: string): Promise<boolean> {
    if (one === other) return true
    const [a, b] = await Promise.all([one, other].map((path) => stat(path).catch(() => undefined)))
    return !!a && !!b && a.ino !== 0 && a.ino === b.ino && a.dev === b.dev
  }

  /** Offers the changes a session that ended without saving left behind for this file. */
  async function offerRecovery(session: Session, copy: string): Promise<void> {
    // after any removal still on its way from a board that was just closed
    const found = await inTurn(() => readRecovery(copy, session.board))
    // a tab that went while its file was opening leaves the copy for the next open to offer
    if (!found || session.closed) return
    const dialog = session.wc.context.dialog
    if (!dialog) return
    const prompt = {
      type: 'question' as const,
      buttons: [tm('recoveryRestore'), tm('recoveryDiscard')],
      defaultId: 0,
      cancelId: 1,
      message: tm('recoveryFound'),
      detail: recoveryCopyDiskNewer(found.written, session.modified ?? 0)
        ? `${tm('recoveryFoundDetail')}\n\n${tm('recoveryDiskNewer')}`
        : tm('recoveryFoundDetail'),
    }
    const { response } = await dialog.showMessageBox(prompt)
    // a prompt that went with its tab was not answered
    if (session.closed) return
    if (response !== 0) {
      await inTurn(() => remove(copy))
      return
    }
    // unsaved again, with its copy kept until it is saved
    session.board = found.board
    session.savedRevision = -1
    session.copied = found.board
  }

  // Recovery files are written, moved and removed one at a time, in the order asked for.
  let disk: Promise<unknown> = Promise.resolve()
  function inTurn<T>(task: () => Promise<T>): Promise<T> {
    const run = disk.then(task)
    disk = run.catch(() => {})
    return run
  }
  const remove = (path: string) => rm(path, { force: true }).catch(() => {})

  /**
   * Throws away what was kept of the session's unsaved changes, and the copies in `also`;
   * a draft that is `keep` stays. Settles once the files are gone.
   */
  function clearRecovery(session: Session, also: string[] = [], keep?: string): Promise<void> {
    const { draft } = session
    session.copied = undefined
    session.draft = undefined
    return inTurn(async () => {
      // read in its turn: a rename asked for earlier has moved the copy by now
      const copies = new Set(session.copy ? [session.copy, ...also] : also)
      for (const copy of copies) await remove(copy)
      if (draft && !(keep && (await sameFile(draft, keep)))) await remove(draft)
    })
  }

  function writeRecovery(session: Session): Promise<void> {
    return inTurn(async () => {
      const { board } = session
      if (session.saving) return
      if (!isDirty(session)) {
        // undone back to what is saved: the copy would offer changes that were taken back
        const { draft, copy } = session
        session.copied = undefined
        session.draft = undefined
        if (copy) await remove(copy)
        if (draft) await remove(draft)
        return
      }
      if (board === session.copied || givenUp(session, board)) return
      session.draft ??= session.copy
        ? undefined
        : draftPathIn(options.defaultSaveDir(), fileNameOf(board.title, tm('untitledBoard')), new Date())
      const target = session.copy ?? session.draft!
      await mkdir(dirname(target), { recursive: true })
      await atomicWriteFile(target, Buffer.from(encodeBoard(board)))
      session.copied = board
    })
  }

  // a board still opening, or waiting on its recovery prompt, has nothing new to keep
  const backUp = (session: Session) =>
    (session.ready ? writeRecovery(session) : Promise.resolve()).catch((error: unknown) =>
      console.warn('[whiteboard] recovery copy failed:', error),
    )

  let round: Promise<void> | undefined
  /** Writes a recovery copy of every board that has changed since its last one. */
  function backUpWhiteboards(): Promise<void> {
    round ??= Promise.all([...sessions.values()].map(backUp))
      .then(() => {})
      .finally(() => (round = undefined))
    return round
  }

  /** For a close that drops the changes without asking: the next open does not offer them back. */
  function discardWhiteboardRecovery(wc: WhiteboardClient): Promise<void> {
    const session = sessions.get(wc.id)
    if (!session) return Promise.resolve()
    session.dropped = session.board
    session.drops = (session.drops ?? 0) + 1
    return clearRecovery(session)
  }

  async function importVisio(session: Session, path: string): Promise<void> {
    const { bytes } = await readWhole(path, MAX_VISIO_BYTES, 'errVisioTooLarge')
    const drawing = await readVsdx(bytes).catch((error: unknown) => {
      if (!(error instanceof VsdxError)) throw error
      throw new Error(tm(error.code === 'legacy-binary' ? 'errVisioLegacy' : 'errVisioInvalid'))
    })
    const { board, notes } = visioToBoard(drawing, { title: basename(path, extname(path)) })
    session.board = board
    session.notes = notes
  }

  const legacyVisioMessage = (): string => tm('errVisioLegacy')


  function whiteboardIsDirty(id: string): boolean {
    const session = sessions.get(id)
    return !!session && isDirty(session)
  }

  /** The board as the editor shows it, unsaved changes included. */
  async function whiteboardBoard(wc: WhiteboardClient): Promise<Board> {
    const session = activeSession(wc)
    await session.loaded
    return session.board
  }

  /**
   * Hands operations to the editor, which owns undo and the revision numbers: they land
   * as one undo step and reach this process again as an ordinary board update.
   */
  async function applyWhiteboardOps(
    wc: WhiteboardClient,
    ops: unknown[],
    atomic: boolean,
  ): Promise<ExternalOpsResult> {
    await activeSession(wc).loaded
    const id = randomUUID()
    const key = `${wc.id}:${id}`
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        pendingOps.delete(key)
        reject(new Error('The whiteboard did not answer; nothing was applied.'))
      }, OPS_TIMEOUT_MS)
      pendingOps.set(key, (result) => {
        clearTimeout(timer)
        pendingOps.delete(key)
        resolve(result)
      })
      wc.send(ipc.applyOps, { id, ops, atomic, expires: Date.now() + OPS_DEADLINE_MS })
    })
  }

  /** Saves without a dialog to `path`, which becomes the board's file. */
  async function saveWhiteboardTo(wc: WhiteboardClient, path: string): Promise<void> {
    const session = activeSession(wc)
    if (session.saving) await session.saving
    let failure: unknown
    const saved = await saveWhiteboard(wc, false, undefined, {
      path,
      failed: (error) => (failure = error),
    })
    if (!saved) throw failure instanceof Error ? failure : new Error(tm('saveFailed'))
  }

  function whiteboardFileRenamed(wc: WhiteboardClient, newPath: string): void {
    const session = sessions.get(wc.id)
    if (session?.path) {
      session.path = newPath
      if (!wc.isDestroyed()) wc.send(ipc.path, newPath)
      const move = () =>
        inTurn(async () => {
          const from = session.copy
          const to = await copyOf(newPath)
          if (from && from !== to) {
            const failed = await rename(from, to).then(
              () => undefined,
              (error: NodeJS.ErrnoException) => error,
            )
            // a board that never opened leaves the copy where it is, and goes on looking there
            if (failed && !session.ready && failed.code !== 'ENOENT') return
            if (failed && session.ready) {
              // no copy of another board stays under the new name, and this one is written afresh
              await remove(from)
              await remove(to)
              session.copied = undefined
            }
          }
          session.copy = to
        })
      // a board still opening looks for its copy under the old name first; waiting for that
      // inside the turn would hold up the very read it waits for
      if (session.ready) void move()
      // one that fails to open still takes its copy along, to be offered under the new name
      else void session.loaded.then(move, move)
    } else if (session?.source) session.source = newPath
  }

  function requestWhiteboardSave(contents: WhiteboardClient, asCopy = false): void {
    contents.send(ipc.requestSave, asCopy)
  }

  async function choosePath(session: Session, win: ApiDialogContext): Promise<string | undefined> {
    const name = fileNameOf(session.board.title, tm('untitledBoard'))
    const result = await win.showSaveDialog({
      defaultPath: join(
        session.path
          ? dirname(session.path)
          : session.source
            ? dirname(session.source)
            : (session.folder ?? workspace?.newFileFolder(session.wc.context) ?? options.defaultSaveDir()),
        session.path ? basename(session.path) : `${name}.${BOARD_EXTENSION}`,
      ),
      filters: [{ name: tm('filterWhiteboard'), extensions: [BOARD_EXTENSION] }],
    })
    if (result.canceled || !result.filePath) return
    return result.filePath.toLowerCase().endsWith(`.${BOARD_EXTENSION}`)
      ? result.filePath
      : `${result.filePath}.${BOARD_EXTENSION}`
  }

  function saveWhiteboard(
    wc: WhiteboardClient,
    asCopy: boolean,
    host?: ApiDialogContext,
    // a save nobody is watching: the path is given and a failure is reported, not shown
    silent?: { path: string; failed: (error: unknown) => void; auto?: boolean },
  ): Promise<boolean> {
    const session = activeSession(wc)
    if (session.saving) return session.saving
    const win = host ?? wc.context.dialog
    if (!win && !silent) return Promise.resolve(false)
    const { drops } = session
    session.saving = (async () => {
      await session.loaded
      // a recovery copy on its way must not land over what this writes
      await disk
      const snapshot = session.board
      const revision = session.revision
      const path =
        silent?.path ?? (!session.path || asCopy ? await choosePath(session, win!) : session.path)
      if (!path || wc.isDestroyed()) return false
      const writePath = await realpath(path).catch(() => path)
      const pathKey = process.platform === 'win32' ? writePath.toLowerCase() : writePath
      if (savingPaths.has(pathKey)) throw new Error(tm('errSavingElsewhere'))
      savingPaths.add(pathKey)
      try {
        for (const other of sessions.values()) {
          if (
            other !== session &&
            other.path &&
            (await realpath(other.path).catch(() => other.path)) === writePath
          ) {
            throw new Error(tm('errOpenElsewhere'))
          }
        }
        const sameFile =
          !!session.path && (await realpath(session.path).catch(() => session.path)) === writePath
        if (
          sameFile &&
          (await stat(writePath).catch(() => undefined))?.mtimeMs !== session.modified
        ) {
          throw new Error(tm('errChangedOnDisk'))
        }
        // given up since this began, whatever was edited between: nothing nobody asked for
        // is written
        if (silent?.auto && (session.drops !== drops || givenUp(session, snapshot))) return true
        await atomicWriteFile(writePath, Buffer.from(encodeBoard(snapshot)))
        session.modified = (await stat(writePath)).mtimeMs
        // gone before the save is reported, with whatever an earlier board left for this file;
        // what was edited meanwhile is copied again for it
        const copy = await copyOf(writePath)
        await clearRecovery(session, [copy], writePath)
        session.copy = copy
        session.path = path
        session.source = undefined
        session.savedRevision = revision
        if (!wc.isDestroyed()) {
          options.saved?.(wc.context, path)
          wc.send(ipc.saved, revision)
          wc.send(ipc.path, path)
        }
        return true
      } finally {
        savingPaths.delete(pathKey)
      }
    })()
      .catch(async (error: unknown) => {
        if (silent) silent.failed(error)
        else if (win && !wc.isDestroyed()) {
          await win.showMessageBox({
            type: 'error',
            message: tm('saveFailed'),
            detail: error instanceof Error ? error.message : String(error),
          })
        }
        return false
      })
      .finally(() => {
        session.saving = undefined
      })
    return session.saving
  }

  async function requestWhiteboardClose(
    wc: WhiteboardClient,
    win: ApiDialogContext,
  ): Promise<boolean> {
    const session = sessions.get(wc.id)
    if (!session) return true
    // set before waiting, so no silent save starts once the board is on its way out
    session.asking = true
    try {
      while (session.saving) await session.saving
      if (!whiteboardIsDirty(wc.id)) return true
      const { response } = await win.showMessageBox({
        type: 'warning',
        message: tm('closeUnsavedMsg'),
        buttons: [tm('btnSave'), tm('btnDontSave'), tm('btnCancel')],
        defaultId: 0,
        cancelId: 2,
      })
      if (response === 1) {
        await discardWhiteboardRecovery(wc)
        return true
      }
      return response === 0 && (await saveWhiteboard(wc, false, win)) && !whiteboardIsDirty(wc.id)
    } finally {
      session.asking = false
    }
  }
  const track = (context: ApiContext, path?: string | null, folder?: string): Session => {
    if (context.signal?.aborted) throw new Error('Whiteboard session has closed.')
    const id = rendererStateKey(context)
    if (!id) throw new Error('Whiteboard requires a renderer or session identity.')
    const existing = sessions.get(id)
    if (existing) {
      existing.wc.context = { ...existing.wc.context, ...context }
      return existing
    }
    const wc: WhiteboardClient = {
      id,
      context,
      closed: false,
      isDestroyed: () => wc.closed || wc.context.signal?.aborted === true,
      send: (channel, payload) => {
        if (!wc.isDestroyed()) wc.context.emit?.(channel, payload)
      },
    }
    const imported = !!path && VISIO_RE.test(path)
    const session: Session = {
      wc,
      path: imported ? undefined : path ?? undefined,
      source: imported ? path! : undefined,
      folder,
      board: blankBoard(tm('untitledBoard')),
      revision: 0,
      savedRevision: 0,
      loaded: Promise.resolve(),
    }
    sessions.set(id, session)
    if (path) {
      session.loaded = imported ? importVisio(session, path) : loadFile(session, path)
      void session.loaded.then(() => { session.ready = !session.closed }, () => {})
    } else session.ready = true
    context.signal?.addEventListener('abort', () => forget(context), { once: true })
    return session
  }

  const sessionFor = (context: ApiContext): Session => {
    const url = typeof context.meta?.url === 'string' ? context.meta.url : ''
    const path = new URL(url, 'http://localhost').searchParams.get('path')
    return track(context, path && path.length <= 4096 ? path : undefined)
  }
  const clientFor = (context: ApiContext) => sessionFor(context).wc
  const activeSession = (wc: WhiteboardClient): Session => {
    const session = sessions.get(wc.id)
    if (!session) throw new Error('Whiteboard session is unavailable.')
    return session
  }

  const forget = (context: ApiContext): void => {
    const id = rendererStateKey(context)
    const session = id ? sessions.get(id) : undefined
    if (!session) return
    if (session.ready) {
      if (isDirty(session)) void backUp(session)
      else void clearRecovery(session)
    }
    session.closed = true
    session.wc.closed = true
    sessions.delete(id!)
  }

  const load = async (context: ApiContext) => {
    const session = sessionFor(context)
    await session.loaded
    const dirty = isDirty(session)
    session.revision = 0
    session.savedRevision = dirty ? -1 : 0
    const importNotes = session.notes
    session.notes = undefined
    return {
      board: session.board,
      dirty,
      path: session.path,
      importNotes,
      language: currentLang(),
      theme: options.theme(),
      aiModelSettings: options.aiModelSettings,
      insertTargets: !!options.insertPicture,
      copied: !!copied,
    }
  }

  const update = (context: ApiContext, board: unknown, revision: unknown): void => {
    const session = sessionFor(context)
    if (!Number.isSafeInteger(revision)) return
    const value = boardSchema.safeParse(board)
    if (!value.success) return
    session.board = value.data
    session.revision = revision as number
  }

  const copyObjects = (context: ApiContext, shapes: unknown, picked: unknown): void => {
    const sender = clientFor(context)
    const objects = copiedShapes.safeParse(shapes)
    const picks = copiedPicks.safeParse(picked)
    if (!objects.success || !picks.success) return
    copied = { shapes: objects.data, picked: picks.data, from: sender.id }
    for (const { wc } of sessions.values()) {
      if (wc !== sender) wc.send(ipc.copied)
    }
  }

  const copiedObjects = (context: ApiContext): CopiedObjects | undefined => {
    const wc = clientFor(context)
    if (!copied) return
    return { shapes: copied.shapes, picked: copied.picked, own: copied.from === wc.id }
  }

  const save = async (context: ApiContext, asCopy = false): Promise<boolean> => {
    const wc = clientFor(context)
    const session = activeSession(wc)
    while (session.auto) await session.auto
    return saveWhiteboard(wc, asCopy)
  }

  const autoSave = async (context: ApiContext): Promise<boolean> => {
    const session = sessionFor(context)
    while (session.saving) await session.saving
    if (!session.ready || !session.path || session.asking || givenUp(session, session.board) || !isDirty(session)) return true
    session.auto = saveWhiteboard(session.wc, false, undefined, {
      path: session.path,
      failed: (error) => console.warn('[whiteboard] auto save failed:', error),
      auto: true,
    }).finally(() => { session.auto = undefined })
    return session.auto
  }

  const exportPdf = async (context: ApiContext, svg: unknown, width: unknown, height: unknown) => {
    sessionFor(context)
    const validSide = (value: unknown): value is number =>
      Number.isSafeInteger(value) && (value as number) > 0 && (value as number) <= 4096
    if (typeof svg !== 'string' || !svg.startsWith('<svg') || svg.length > MAX_BOARD_BYTES * 2) throw new Error('Invalid whiteboard export.')
    if (!validSide(width) || !validSide(height)) throw new Error('Invalid whiteboard export size.')
    if (!options.exportPdf) throw new Error('Whiteboard PDF export is unavailable in this host.')
    return options.exportPdf(pdfPageHtml(svg, width, height), width, height)
  }

  const exportVisio = async (context: ApiContext, only?: unknown) => {
    const session = sessionFor(context)
    await session.loaded
    const { board, path } = session
    const ids = only === undefined ? undefined : new Set(copiedPicks.parse(only))
    const shapes = ids ? board.shapes.filter((shape) => ids.has(shape.id)) : board.shapes
    return writeVsdx(boardToVisio({ ...board, shapes }).pages, {
      title: path ? basename(path, extname(path)) : board.title,
    })
  }

  const copyPicture = (context: ApiContext, dataUrl: unknown, width: unknown, height: unknown) => {
    sessionFor(context)
    const picture = parseBoardPicture(dataUrl, width, height)
    if (options.copyPicture) return options.copyPicture(context, picture)
    if (!context.clipboard) throw new Error('Clipboard is unavailable in this host.')
    context.clipboard.writeBuffer('image/png', Buffer.from(picture.base64, 'base64'))
  }

  const insertPicture = async (context: ApiContext, target: unknown, dataUrl: unknown, width: unknown, height: unknown) => {
    sessionFor(context)
    if (!options.insertPicture || (target !== 'docs' && target !== 'slides')) throw new Error('Invalid insert target.')
    await options.insertPicture(context, target, parseBoardPicture(dataUrl, width, height))
  }

  const openLink = (context: ApiContext, link: unknown) => {
    const session = sessionFor(context)
    if (!session.board.shapes.some((shape) => shape.link === link)) return
    const url = safeExternalUrl(link, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
    if (url) return (context.openExternal ?? options.openExternal)?.(url)
  }

  const opsApplied = (context: ApiContext, id: unknown, result: unknown): void => {
    const session = sessionFor(context)
    if (typeof id !== 'string') return
    const parsed = externalOpsResult.safeParse(result)
    if (parsed.success) pendingOps.get(session.wc.id + ':' + id)?.(parsed.data)
  }

  const register = (core: BackendCore): void => {
    workspace = core.paths
    core.paths.observe(function* (){
      for(const {wc,path} of sessions.values()){
        if(path&&wc.context.transport!=='electron'&&!wc.isDestroyed())yield {path,move:(target:string)=>whiteboardFileRenamed(wc,target)}
      }
    })
    core.register(ipc.load, (_params, context) => load(context))
    core.register(ipc.update, (params, context) => {
      const args = Array.isArray(params) ? params : []
      update(context, args[0], args[1])
    })
    core.register(ipc.save, (asCopy, context) => save(context, asCopy === true))
    core.register(ipc.autoSave, (_params, context) => autoSave(context))
    core.register(ipc.exportPdf, (params, context) => {
      const args = Array.isArray(params) ? params : []
      return exportPdf(context, args[0], args[1], args[2])
    })
    core.register(ipc.exportVisio, (only, context) => exportVisio(context, only))
    core.register(ipc.copyObjects, (params, context) => {
      const args = Array.isArray(params) ? params : []
      copyObjects(context, args[0], args[1])
    })
    core.register(ipc.copiedObjects, (_params, context) => copiedObjects(context))
    core.register(ipc.copyPicture, (params, context) => {
      const args = Array.isArray(params) ? params : []
      return copyPicture(context, args[0], args[1], args[2])
    })
    core.register(ipc.insertPicture, (params, context) => {
      const args = Array.isArray(params) ? params : []
      return insertPicture(context, args[0], args[1], args[2], args[3])
    })
    core.register(ipc.openLink, (link, context) => openLink(context, link))
    core.register(ipc.opsApplied, (params, context) => {
      const args = Array.isArray(params) ? params : []
      opsApplied(context, args[0], args[1])
    })
  }

  const timer = setInterval(() => void backUpWhiteboards(), RECOVERY_INTERVAL_MS)
  timer.unref()
  return {
    register,
    legacyVisioMessage,
    track: (context: ApiContext, path?: string | null, folder?: string) => { track(context, path, folder) },
    load, update, copyObjects, copiedObjects, save, autoSave, exportPdf, exportVisio,
    copyPicture, insertPicture, openLink, opsApplied, forget,
    backUp: backUpWhiteboards,
    backUpSession: (context: ApiContext) => backUp(sessionFor(context)),
    discardRecovery: (context: ApiContext) => discardWhiteboardRecovery(clientFor(context)),
    isDirty: (context: ApiContext) => {
      const key = rendererStateKey(context)
      return key ? whiteboardIsDirty(key) : false
    },
    board: (context: ApiContext) => whiteboardBoard(clientFor(context)),
    applyOps: (context: ApiContext, ops: unknown[], atomic: boolean) => applyWhiteboardOps(clientFor(context), ops, atomic),
    saveTo: (context: ApiContext, path: string) => saveWhiteboardTo(clientFor(context), path),
    fileRenamed: (context: ApiContext, path: string) => whiteboardFileRenamed(clientFor(context), path),
    requestSave: (context: ApiContext, asCopy = false) => requestWhiteboardSave(clientFor(context), asCopy),
    requestClose: (context: ApiContext, dialog: ApiDialogContext) => requestWhiteboardClose(clientFor(context), dialog),
    close: async () => { clearInterval(timer); await backUpWhiteboards(); await disk },
  }
}

export type WhiteboardRuntimeService = ReturnType<typeof createWhiteboardRuntimeService>

export function registerWhiteboardRuntimeService(core: BackendCore, options: WhiteboardRuntimeOptions): WhiteboardRuntimeService {
  const service = createWhiteboardRuntimeService(options)
  service.register(core)
  return service
}
