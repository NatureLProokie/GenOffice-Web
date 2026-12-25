import { readFile, stat } from 'node:fs/promises'
import { basename, extname, resolve } from 'node:path'
import type { ActionFileLabels, ApiContext, LinkedDeckRef, ShowInkOp } from '@genoffice/api-contract'
import { getSlideNotes, getSlideNotesEquations, openPptx, readCustomShows } from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import { EMU_PER_PX_96 } from '@genoffice/pptx-render'
import { convertPptToPptx } from '@genoffice/ppt2pptx'
import type { BackendCore } from './core'
import type { SlidesSession } from './slides-runtime-service'
import { actionFilePath, opensAsProgram } from './slides-action-file'
import { rendererStateKey } from './renderer-state-key'
import { writeDeckFile } from './slides-storage'

export interface SlidesLinkedServiceOptions {
  session(context: ApiContext): SlidesSession | null
  sessions(): Iterable<SlidesSession>
  render(session: SlidesSession): unknown[]
  transact(session: SlidesSession, context: ApiContext, request: Parameters<typeof runTxn>[1]): ReturnType<typeof runTxn>
  notify(session: SlidesSession, context: ApiContext): void
  presenterId?: (senderId: number) => number | undefined
  prepare?: (session: SlidesSession) => void | Promise<void>
  labels?: () => { save: string; discard: string; cancel: string; saveMessage: (path: string) => string }
}

export function registerSlidesLinkedService(core: BackendCore, options: SlidesLinkedServiceOptions) {
  const linkedDecks = new Map<string, SlidesSession[]>()
  const pending = new Map<string, SlidesSession>()
  const contexts = new Set<string>()

  const keyFor = (context: ApiContext): string | null => {
    const key = rendererStateKey(context)
    if (key && !contexts.has(key)) {
      contexts.add(key)
      context.signal?.addEventListener('abort', () => {
        linkedDecks.delete(key)
        pending.delete(key)
        contexts.delete(key)
      }, { once: true })
    }
    return key
  }

  const showSession = (context: ApiContext): SlidesSession | null => {
    const presenterId = typeof context.senderId === 'number' ? options.presenterId?.(context.senderId) : undefined
    const key = presenterId === undefined ? keyFor(context) : rendererStateKey({ ...context, senderId: presenterId })
    return (key && linkedDecks.get(key)?.at(-1)) || options.session(context)
  }

  const ownerOf = (linked: SlidesSession): SlidesSession | undefined =>
    [...options.sessions()].find((session) => session.opened === linked.opened ||
      !!session.path && !!linked.path && resolve(session.path) === resolve(linked.path))

  const readLinked = async (path: string, fitWidthPx: number): Promise<SlidesSession | null> => {
    const extension = extname(path).toLowerCase()
    if (!['.pptx', '.pptm', '.ppsx', '.ppsm', '.potx', '.potm', '.ppt', '.pps', '.pot'].includes(extension)) return null
    const owner = [...options.sessions()].find((session) => session.path && resolve(session.path) === resolve(path))
    if (owner) return { ...owner, fitWidthPx }
    const raw = new Uint8Array(await readFile(path))
    const legacy = ['.ppt', '.pps', '.pot'].includes(extension) && raw[0] === 0xd0 && raw[1] === 0xcf
    const opened = await openPptx(legacy ? (await convertPptToPptx(raw)).bytes : raw)
    if (!opened.deck.slides.length) return null
    const session: SlidesSession = { path, opened, fitWidthPx, undoStack: [], redoStack: [] }
    await options.prepare?.(session)
    return session
  }

  const approvedFile = async (context: ApiContext, target: string, labels: ActionFileLabels): Promise<string | null> => {
    const session = showSession(context)
    if (!session || typeof target !== 'string' || !labels || !context.dialog) return null
    const path = actionFilePath(target, session.path || null)
    const info = path ? await stat(path).catch(() => null) : null
    if (!path || !info?.isFile() || opensAsProgram(path)) {
      await context.dialog.showMessageBox({
        type: 'warning', message: path && info?.isFile() ? labels.blocked : labels.missing,
        detail: path ?? target,
      })
      return null
    }
    const answer = await context.dialog.showMessageBox({
      type: 'question', buttons: [labels.open, labels.cancel], defaultId: 1, cancelId: 1,
      message: labels.ask.replace('{name}', basename(path)), detail: path + '\n\n' + labels.warn,
    })
    return answer.response === 0 && !context.signal?.aborted ? path : null
  }

  core.register('slides:open-action-file', async (params, context) => {
    const [target, labels] = Array.isArray(params) ? params : []
    if (!context.openFile) return false
    const path = await approvedFile(context, typeof target === 'string' ? target : '', labels as ActionFileLabels)
    return !!path && context.openFile(path)
  })

  core.register('slides:open-linked-deck', async (params, context) => {
    const [link, labels] = Array.isArray(params) ? params : []
    const key = keyFor(context)
    const own = options.session(context)
    if (!key || !own || !link) return null
    const path = await approvedFile(
      context,
      typeof (link as LinkedDeckRef).target === 'string' ? (link as LinkedDeckRef).target : '',
      labels as ActionFileLabels,
    )
    if (!path) return null
    const linked = await readLinked(path, own.fitWidthPx).catch(() => null)
    if (!linked) {
      await context.openFile?.(path)
      return null
    }
    if (context.signal?.aborted || options.session(context) !== own) return null
    const ids = [...(linked.opened.archive.readText('ppt/presentation.xml') ?? '')
      .matchAll(/<p:sldId\b[^>]*\bid="(\d+)"/g)].map((match) => Number(match[1]))
    const count = linked.opened.deck.slides.length
    const ref = link as LinkedDeckRef
    const byId = ref.slideId && ids.length === count ? ids.indexOf(ref.slideId) : -1
    const startAt = byId >= 0 ? byId : ref.slide && ref.slide >= 1 && ref.slide <= count ? ref.slide - 1 : 0
    try {
      const result = {
        slides: options.render(linked), startAt, customShows: readCustomShows(linked.opened),
        canKeepInk: !!ownerOf(linked) || extname(path).toLowerCase() === '.pptx',
        notes: linked.opened.deck.slides.map((slide) => ({
          text: getSlideNotes(linked.opened.archive, slide.path),
          equations: getSlideNotesEquations(linked.opened.archive, slide.path),
        })),
      }
      pending.set(key, linked)
      return result
    } catch {
      return null
    }
  })

  core.register('slides:activate-linked-deck', (_params, context) => {
    const key = keyFor(context)
    const linked = key && pending.get(key)
    if (!key || !linked) return false
    pending.delete(key)
    linkedDecks.set(key, [...(linkedDecks.get(key) ?? []), linked])
    return true
  })

  const inkOps = (session: SlidesSession, input: ShowInkOp): Parameters<typeof runTxn>[1]['ops'] => {
    if (!input || !Array.isArray(input.slides) || !Number.isFinite(input.fitWidthPx) || input.fitWidthPx <= 0) return []
    const scale = input.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    return input.slides.flatMap((item) => {
      if (!item || !Number.isInteger(item.slideIndex) || !session.opened.deck.slides[item.slideIndex] ||
          typeof item.ink?.base64 !== 'string' || !Array.isArray(item.ink.strokes) || !item.ink.strokes.length ||
          !item.ink.strokes.every((stroke) => Array.isArray(stroke.points) && stroke.points.every(Number.isFinite))) return []
      return [{
        op: 'addInk', target: { slide: item.slideIndex },
        strokes: item.ink.strokes.map((stroke) => ({
          ...stroke, points: stroke.points.map((point) => Math.round(point / scale * EMU_PER_PX_96)),
        })), picture: new Uint8Array(Buffer.from(item.ink.base64, 'base64')),
      } as Parameters<typeof runTxn>[1]['ops'][number]]
    })
  }

  core.register('slides:keep-linked-deck-ink', async (input, context) => {
    const key = keyFor(context)
    const linked = key && linkedDecks.get(key)?.at(-1)
    if (!key || !linked || !inkOps(linked, input).length) return 'discarded'
    const keepInWindow = (owner: SlidesSession): 'kept' | 'discarded' | 'cancel' => {
      const ops = inkOps(owner, input)
      if (!ops.length) return 'discarded'
      if (!options.transact(owner, context, { ops }).applied) return 'cancel'
      options.notify(owner, context)
      return 'kept'
    }
    const owner = ownerOf(linked)
    if (owner) return keepInWindow(owner)
    if (extname(linked.path).toLowerCase() !== '.pptx') return 'discarded'
    if (!context.dialog) return 'cancel'
    const labels = options.labels?.() ?? {
      save: 'Save', discard: "Don't Save", cancel: 'Cancel',
      saveMessage: (path: string) => 'Save ink annotations to ' + path + '?',
    }
    const answer = await context.dialog.showMessageBox({
      type: 'warning', message: labels.saveMessage(linked.path),
      buttons: [labels.save, labels.discard, labels.cancel], defaultId: 0, cancelId: 2,
    })
    if (answer.response === 2) return 'cancel'
    if (answer.response !== 0 || context.signal?.aborted || linkedDecks.get(key)?.at(-1) !== linked) return 'discarded'
    try {
      const now = await readLinked(linked.path, linked.fitWidthPx)
      const opened = ownerOf(linked) ?? (now ? ownerOf(now) : undefined)
      if (opened) return keepInWindow(opened)
      if (!now || context.signal?.aborted || linkedDecks.get(key)?.at(-1) !== linked) return 'discarded'
      const ops = inkOps(now, input)
      if (!ops.length || !runTxn(now.opened, { ops }).applied) return 'cancel'
      await writeDeckFile(now, linked.path)
      linked.opened = now.opened
      return 'kept'
    } catch (error) {
      await context.dialog.showMessageBox({ type: 'error', message: String(error) })
      return 'cancel'
    }
  })

  core.register('slides:linked-deck-slides', (_params, context) => {
    const key = keyFor(context)
    const linked = key && linkedDecks.get(key)?.at(-1)
    return linked ? options.render(ownerOf(linked) ?? linked) : null
  })

  core.register('slides:close-linked-deck', (pendingOnly, context) => {
    const key = keyFor(context)
    if (!key) return
    pending.delete(key)
    if (pendingOnly) return
    const frames = linkedDecks.get(key) ?? []
    if (frames.length <= 1) linkedDecks.delete(key)
    else linkedDecks.set(key, frames.slice(0, -1))
  })

  return { showSession }
}
