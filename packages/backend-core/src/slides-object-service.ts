import { watch } from 'node:fs'
import { mkdir, readFile, stat, writeFile } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import { basename, dirname, extname, join } from 'node:path'
import { tmpdir } from 'node:os'
import type { ApiContext, ActionFileLabels } from '@genoffice/api-contract'
import {
  blankOlePackage, findOleObject, isOlePackageExt, NEW_OLE_EXTS,
  oleShowsContent, OLE_PACKAGE_KINDS, readOlePackage,
  type OleObjectExt, type OlePreview,
} from '@genoffice/pptx-engine'
import { readPackageObject, rewritePackageObject, writePackageObject } from '@genoffice/compound-file'
import type { runTxn } from '@genoffice/pptx-ops'
import { EMU_PER_PT, EMU_PER_PX_96 } from '@genoffice/pptx-render'
import type { BackendCore } from './core'
import type { SlidesSession } from './slides-runtime-service'
import type { ObjectPreview } from './object-preview'
import { rendererStateKey } from './renderer-state-key'
import { opensAsProgram } from './slides-action-file'

const MAX_OBJECT_BYTES = 512 * 1024 * 1024
type Transaction = Parameters<typeof runTxn>[1]

export interface SlidesObjectServiceOptions {
  session(context: ApiContext): SlidesSession | null
  transact(session: SlidesSession, context: ApiContext, request: Transaction): ReturnType<typeof runTxn>
  render(session: SlidesSession): unknown[]
  canEdit?: (context: ApiContext) => boolean
  preview?: (bytes: Uint8Array, ext: string, signal?: AbortSignal) => Promise<ObjectPreview | null>
  labels?: () => { title: string; officeFiles: string; allFiles: string }
}

export function registerSlidesObjectService(core: BackendCore, options: SlidesObjectServiceOptions): void {
  const pickedObjects = new Map<string, { owner: string; path: string; ext: OleObjectExt }>()
  const watchers = new Map<string, Set<() => void>>()
  const owners = new Map<string, ApiContext>()

  const editable = (context: ApiContext, session: SlidesSession) =>
    !context.signal?.aborted && !session.readOnly && options.canEdit?.(context) !== false

  const ownerFor = (context: ApiContext): string | null => {
    const owner = rendererStateKey(context)
    if (owner && !owners.has(owner)) {
      owners.set(owner, context)
      context.signal?.addEventListener('abort', () => {
        owners.delete(owner)
        for (const [token, picked] of pickedObjects) {
          if (picked.owner === owner) pickedObjects.delete(token)
        }
        for (const close of watchers.get(owner) ?? []) close()
        watchers.delete(owner)
      }, { once: true })
    }
    return owner
  }

  const previewFor = async (bytes: Uint8Array, ext: string, signal?: AbortSignal): Promise<OlePreview | null> => {
    const drawn = await options.preview?.(bytes, ext, signal).catch(() => null)
    return drawn && drawn.widthPt > 0 && drawn.heightPt > 0
      ? { png: drawn.png, cx: Math.round(drawn.widthPt * EMU_PER_PT), cy: Math.round(drawn.heightPt * EMU_PER_PT) }
      : null
  }

  const followCopy = (
    context: ApiContext, session: SlidesSession, file: string,
    slidePath: string, reference: string, initial: Uint8Array, ext: OleObjectExt,
  ): void => {
    const owner = ownerFor(context)
    if (!owner) return
    let last = Buffer.from(initial)
    let timer: ReturnType<typeof setTimeout> | undefined
    let queue = Promise.resolve()
    let closed = false
    const takeBack = async () => {
      if (closed || options.session(context) !== session || !editable(context, session)) return
      const info = await stat(file).catch(() => null)
      if (!info?.isFile() || info.size === 0 || info.size > MAX_OBJECT_BYTES) return
      const bytes = await readFile(file).catch(() => null)
      if (!bytes?.length || bytes.length > MAX_OBJECT_BYTES || bytes.equals(last)) return
      const index = session.opened.deck.slides.findIndex((slide) => slide.path === slidePath)
      const slide = session.opened.deck.slides[index]
      const found = slide && findOleObject(slide, reference)
      const held = found && readOlePackage(session.opened, slide, found.el)
      if (!found || !held || held.ext !== ext) return
      const data = ext === 'bin' ? rewritePackageObject(held.bytes, bytes, MAX_OBJECT_BYTES) : bytes
      if (!data) return
      const preview = ext !== 'bin' && oleShowsContent(found.el, slide) ? await previewFor(data, ext, context.signal) : null
      if (closed || options.session(context) !== session || !editable(context, session)) return
      const at = session.opened.deck.slides.findIndex((candidate) => candidate.path === slidePath)
      const nowSlide = session.opened.deck.slides[at]
      const now = nowSlide && findOleObject(nowSlide, reference)
      const current = now && readOlePackage(session.opened, nowSlide, now.el)
      if (!now || !current || !Buffer.from(current.bytes).equals(Buffer.from(held.bytes))) return
      const result = options.transact(session, context, { ops: [{
        op: 'setOleObjectData', target: { slide: at, el: reference },
        ...(now.group ? { group: now.group } : {}), bytes: data,
        ...(preview ? { preview } : {}),
      }] })
      if (!result.applied) return
      last = bytes
      context.emit?.('slides:deck-changed', {
        slides: options.render(session), size: { ...session.opened.deck.size },
      })
    }
    const watcher = watch(dirname(file), () => {
      clearTimeout(timer)
      timer = setTimeout(() => { queue = queue.then(takeBack).catch(() => {}) }, 600)
      timer.unref?.()
    })
    watcher.on('error', () => {})
    watcher.unref()
    const close = () => { closed = true; clearTimeout(timer); watcher.close() }
    const owned = watchers.get(owner) ?? new Set()
    owned.add(close)
    watchers.set(owner, owned)
  }

  core.register('slides:pick-object-file', async (_params, context) => {
    const owner = ownerFor(context)
    if (!owner || !context.dialog) return null
    const labels = options.labels?.() ?? { title: 'Insert object', officeFiles: 'Office files', allFiles: 'All files' }
    const selection = await context.dialog.showOpenDialog({
      title: labels.title, properties: ['openFile'], filters: [
        { name: labels.officeFiles, extensions: Object.keys(OLE_PACKAGE_KINDS) },
        { name: labels.allFiles, extensions: ['*'] },
      ],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path || context.signal?.aborted) return null
    if (opensAsProgram(path)) return { blocked: true as const }
    for (const [token, picked] of pickedObjects) {
      if (picked.owner === owner) pickedObjects.delete(token)
    }
    const named = extname(path).slice(1).toLowerCase()
    const token = randomUUID()
    pickedObjects.set(token, { owner, path, ext: isOlePackageExt(named) ? named : 'bin' })
    return { token, name: basename(path), ext: named }
  })

  core.register('slides:insert-object', async (op, context) => {
    const session = options.session(context)
    if (!session || !op || !Number.isInteger(op.slideIndex) || !editable(context, session) ||
        ![op.wPx, op.hPx, op.fitWidthPx].every((value) => Number.isFinite(value) && value > 0) ||
        typeof op.iconBase64 !== 'string') return null
    const slidePath = session.opened.deck.slides[op.slideIndex]?.path
    if (!slidePath) return null
    let bytes: Uint8Array
    let ext: OleObjectExt
    if (op.create) {
      if (!NEW_OLE_EXTS.includes(op.create)) return null
      ext = op.create
      bytes = await blankOlePackage(op.create)
    } else {
      const picked = op.token ? pickedObjects.get(op.token) : undefined
      if (!picked || picked.owner !== ownerFor(context)) return null
      pickedObjects.delete(op.token!)
      const info = await stat(picked.path).catch(() => null)
      if (!info?.isFile() || info.size > MAX_OBJECT_BYTES) return null
      const raw = await readFile(picked.path).catch(() => null)
      if (!raw || raw.length > MAX_OBJECT_BYTES) return null
      ext = picked.ext
      bytes = ext === 'bin' ? writePackageObject({ fileName: basename(picked.path), data: raw }) : raw
    }
    const preview = op.displayAsIcon === false && ext !== 'bin' ? await previewFor(bytes, ext, context.signal) : null
    const at = session.opened.deck.slides.findIndex((slide) => slide.path === slidePath)
    if (options.session(context) !== session || at < 0 || !editable(context, session)) return null
    const size = session.opened.deck.size
    const scale = op.fitWidthPx / (size.cx / EMU_PER_PX_96)
    const own = ext !== 'bin' && OLE_PACKAGE_KINDS[ext].progId.startsWith('PowerPoint') ? 0.5 : 1
    const fit = preview ? Math.min(own, size.cx / preview.cx, size.cy / preview.cy) : 1
    const cx = Math.max(1, Math.round(preview ? preview.cx * fit : op.wPx / scale * EMU_PER_PX_96))
    const cy = Math.max(1, Math.round(preview ? preview.cy * fit : op.hPx / scale * EMU_PER_PX_96))
    const result = options.transact(session, context, { ops: [{
      op: 'addOleObject', target: { slide: at }, bytes, ext,
      icon: preview?.png ?? new Uint8Array(Buffer.from(op.iconBase64, 'base64')),
      ...(preview ? { content: { cx: preview.cx, cy: preview.cy } } : {}),
      offset: { x: Math.round((size.cx - cx) / 2), y: Math.round((size.cy - cy) / 2), cx, cy },
    }] })
    const sourceId = result.records?.[0]?.created?.[0]
    if (!result.applied || !sourceId) return null
    session.fitWidthPx = op.fitWidthPx
    const slide = options.render(session)[at]
    return slide ? { slide, slideIndex: at, sourceId, asContent: !!preview } : null
  })

  core.register('slides:open-object', async (params, context) => {
    const [slideIndex, sourceId, labels] = Array.isArray(params) ? params : []
    const session = options.session(context)
    const slide = session && typeof slideIndex === 'number' && Number.isInteger(slideIndex)
      ? session.opened.deck.slides[slideIndex] : null
    const found = slide && typeof sourceId === 'string' ? findOleObject(slide, sourceId) : null
    const pkg = session && slide && found ? readOlePackage(session.opened, slide, found.el) : null
    if (!session || !slide || !found || !pkg || !context.openFile) return false
    let name = pkg.ext === 'bin' ? '' : OLE_PACKAGE_KINDS[pkg.ext].name + '.' + pkg.ext
    let bytes = pkg.bytes
    if (pkg.ext === 'bin') {
      const packed = readPackageObject(bytes, MAX_OBJECT_BYTES)
      name = packed ? basename(packed.fileName.replace(/[\\/:]/g, '_')) : ''
      if (!packed || !name || name.startsWith('.') || !context.dialog || !labels) return false
      const words = labels as ActionFileLabels
      if (opensAsProgram(name)) {
        await context.dialog.showMessageBox({ type: 'warning', message: words.blocked, detail: name })
        return true
      }
      const answer = await context.dialog.showMessageBox({
        type: 'question', message: words.ask.replace('{name}', name), detail: words.warn,
        buttons: [words.open, words.cancel], defaultId: 1, cancelId: 1,
      })
      if (answer.response !== 0) return true
      bytes = packed.data
    }
    if (context.signal?.aborted || options.session(context) !== session) return false
    try {
      const dir = join(tmpdir(), 'genoffice-embedded-objects', randomUUID())
      await mkdir(dir, { recursive: true })
      const file = join(dir, name)
      await writeFile(file, bytes)
      if (!await context.openFile(file)) return false
      if (editable(context, session)) followCopy(context, session, file, slide.path, found.ref, bytes, pkg.ext)
      return true
    } catch {
      return false
    }
  })
}
