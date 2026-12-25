import {applySlidesBatch} from './slides-batch'
import {slidesAutomationPath} from './slides-automation'
import {journalReset,type OpLogEntry} from './slides-journal'
import {registerSlidesRecent} from './editor-recent-service'
import { moveFile, renamedDeckPath } from './slides-file-move'
import { OPENABLE_DECK_EXTENSIONS, parseSlidesCreateDocumentRequest } from '@genoffice/api-contract'
import {
  open,
  readFile,
  mkdir,
  readdir,
  rename,
  stat,
  unlink,
  writeFile,
} from 'node:fs/promises'
import type { FileHandle } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import { isDeepStrictEqual } from 'node:util'
import { tmpdir } from 'node:os'
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import {
  builtinLayoutInfos,
  autofitGeneratedTextBoxes,
  createBlankPptx,
  ensureBuiltinLayout,
  ensurePageMaster,
  getSections,
  getSlideAdvanceTime,
  getSlideComments,
  getElementActions,
  getElementLink,
  getSlideActions,
  getSlideLinks,
  getRunLinks,
  getSlideNotes,
  getSlideNotesEquations,
  getChartElementData,
  copyElementData,
  copyGroupMemberData,
  copySlide,
  extractMergeSlideSource,
  promoteSlideBackground,
  defaultNotesPageFrames,
  firstSlideNumber,
  handoutPageTexts,
  notesPageFrames,
  notesPageSize,
  notesPageTexts,
  notesPathForSlide,
  listMasterParts,
  listEmbeddedFonts,
  listReplaceableFonts,
  pageMasterPath,
  parseMasterPart,
  parsePartGuides,
  readPackageThumbnail,
  patchSlideXml,
  pictureEffectBase,
  getSlideTransition,
  getSlideTransitionOptions,
  elementSpid,
  isSupportedImageExt,
  narrationSpids,
  mediaCallSpids,
  animTargets,
  syncDiagramFrames,
  elementDurableId,
  elementAltText,
  elementNvProps,
  findGroupChild,
  connectorGlue,
  followConnectors,
  groupMemberRows,
  groupMemberScale,
  isAspectLockedXml,
  materializeSlide,
  matchesElementRef,
  guideColour,
  guideColourXml,
  listSlideLayouts,
  normalizeSections,
  openPptx,
  parseTheme,
  readCustomShows,
  readShowSetup,
  readSlideTransitionSoundXml,
  readSlideTransitionSoundBytes,
  readSlideSoundBytes,
  readActionSoundBytes,
  readThemeScheme,
  reparseDeck,
  realDiagramLayout,
  readViewSettings,
  readHeaderFooter,
  readHandoutSetup,
  readPageHeaderFooter,
  readReadOnlyRecommended,
  saveTemplateToFile,
  setPackageKind,
  setSlideSize,
  setViewSettings,
  themePalette,
  shouldOfferBuiltinLayouts,
  BUILTIN_LAYOUT_PREFIX,
  type Slide,
  type OpenedPptx,
  type PageMasterKind,
  type DeckGuide,
  type GroupElement,
  type GroupMemberRow,
  type SlideElement,
  type ElementClipboardItem,
  type SlideBundle,
} from '@genoffice/pptx-engine'
import {
  equationLatex,
  mapScriptOps,
  readDeckProperties,
  resolveGroupChildId,
  runTxn,
} from '@genoffice/pptx-ops'
import {
  buildRenderSlide,
  EMU_PER_PX_96,
  EMU_PER_PT,
  formatDateField,
  imageDpiFromBytes,
  imageSizeFromBytes,
  type RenderSlide,
} from '@genoffice/pptx-render'
import type { BackendCore } from './core'
import type { LibraryStore } from './library'
import { atomicWriteFile } from './atomic-write'
import { SlidesRecovery, writeDeckFile } from './slides-storage'
import { tm } from './slides-messages'
import { slideAnimationItems } from './slides-animations'
import { runDocumentCreator } from './document-creation'
import { preparePresentationForOpen, rejectCompoundPresentation } from './slides-import'
import { rendererStateKey } from './renderer-state-key'
import { safeExternalUrl } from '@genoffice/electron-utils/safe-external-url'
import { docxToText } from '@genoffice/file-parse'
import { OUTLINE_EXTENSIONS, outlineKindFor, parseOutline } from './slides-outline'
import { insertOutlineSlides } from './slides-outline-insert'
import { audioFrame, videoFrame, videoSize } from './slides-video-size'
import { unplayableAudioCodec } from './slides-mp4-audio-sniff'
import {
  newPasteCascade,
  pageKey,
  pasteShiftPx,
  recordPaste,
  type PasteCascade,
} from './slides-paste-cascade'
import { compressOps, type CompressCodec } from './slides-picture-compress'
import { registerSlidesObjectService } from './slides-object-service'
import { registerSlidesLinkedService } from './slides-linked-service'
import { actionFilePath } from './slides-action-file'
import type { ObjectPreview } from './object-preview'
import type { FontStoreEnv } from '@genoffice/electron-utils/font-store'
import { registerSlidesFontService } from './slides-font-service'
import { getSlidesFontMetrics, registerEmbeddedFonts, resetSlidesFontMetrics } from './slides-fonts'
import { listMetafileFonts } from './slides-metafile-fonts'
import { shapedMetricsReady } from './slides-shaped-metrics'
import { exportSlidesPdf, type PdfExportWindow } from './slides-pdf-export'
import {
  applyDeckStyle,
  buildPagePptx,
  canvasForSlideSize,
  coverCropFractions,
  draftPageSpecJson,
  expandPageLayout,
  extractPageSpecJson,
  pagePatchFirst,
  pageRepairIssues,
  parseDeckStyle,
  parsePageSpecObject,
  reviewBuiltPage,
  validSlideSize,
  withPicturePlaces,
} from '@genoffice/pipelines/slides'
import {
  fetchRemoteImage,
  MAX_REMOTE_IMAGE_BYTES,
  readBodyCapped,
} from '@genoffice/electron-utils/remote-image'
import { HeuristicMetrics, type FontMetricsProvider } from '@genoffice/pptx-render'
import { loadWithAlternates, readPictureAlternates } from './slides-picture-alternates'
import { rasterImageExt, sniffImageMime } from './slides-media-mime'
import { analyzeMediaTool, documentMediaRoots, generateImageTool } from '@genoffice/ai-search'

export interface SlidesRuntimeServiceOptions {
  mediaLoginError?: () => string
  userDataDir?: string
  defaultSaveDir: () => string
  library: LibraryStore
  uniquePath: (dir: string, name: string) => string
  authorName?: () => string
  createDocument?: (
    request: unknown,
    context: import('@genoffice/api-contract').ApiContext,
  ) => Promise<unknown>
  consumeHeadlessExport?: (senderId: number) => string | null
  consumePendingPath?: (senderId: number) => string | null
  canOpenPath?: (context: import('@genoffice/api-contract').ApiContext, path: string) => boolean
  prepareOpenPath?: (
    context: import('@genoffice/api-contract').ApiContext,
    path: string,
  ) => Promise<string | null>
  readOpenFile?: (
    context: import('@genoffice/api-contract').ApiContext,
    path: string,
  ) => Promise<{ bytes: Uint8Array; recovered?: boolean }>
  pickOpenPath?: (
    context: import('@genoffice/api-contract').ApiContext,
  ) => Promise<string | null>
  onFileOpened?: (
    context: import('@genoffice/api-contract').ApiContext,
    path: string,
  ) => string | void | Promise<string | void>
  untitledSavePath?: (context: import('@genoffice/api-contract').ApiContext) => string | undefined
  saveAsPath?: (
    context: import('@genoffice/api-contract').ApiContext,
    defaultPath: string,
  ) => Promise<string | null>
  onSaved?: (
    context: import('@genoffice/api-contract').ApiContext,
    path: string,
    previousPath?: string | null,
  ) => void | Promise<void>
  clipboardProbe?: () => boolean
  canReadMediaPath?: (
    context: import('@genoffice/api-contract').ApiContext,
    path: string,
  ) => boolean
  chartSchemeLabels?: () => SlidesChartSchemeLabels
  fontMetrics?: () => FontMetricsProvider
  fontStore?: () => FontStoreEnv
  createPdfWindow?: () => PdfExportWindow | Promise<PdfExportWindow>
  canExportPdfPath?: (
    context: import('@genoffice/api-contract').ApiContext,
    path: string,
  ) => boolean
  onPdfExported?: (
    context: import('@genoffice/api-contract').ApiContext,
    path: string,
  ) => void | Promise<void>
  onFontsChanged?: (context: import('@genoffice/api-contract').ApiContext) => void
  imageToPng?: (bytes: Uint8Array) => Promise<Uint8Array | null>
  imageThumbnail?: (
    bytes: Uint8Array,
    maxEdge: number,
  ) => Promise<{ base64: string; mime: string } | null>
  imageCodec?: () => CompressCodec | Promise<CompressCodec>
  objectPreview?: (bytes: Uint8Array, ext: string, signal?: AbortSignal) => Promise<ObjectPreview | null>
  objectLabels?: () => { title: string; officeFiles: string; allFiles: string }
  openSessions?: () => Iterable<SlidesSession>
  presenterId?: (senderId: number) => number | undefined
  prepareLinkedSession?: (session: SlidesSession) => void | Promise<void>
  linkedLabels?: () => {
    save: string
    discard: string
    cancel: string
    saveMessage: (path: string) => string
  }
  getSession?: (
    context: import('@genoffice/api-contract').ApiContext,
  ) => SlidesSession | null | undefined
  canEdit?: (context: import('@genoffice/api-contract').ApiContext) => boolean
  onSessionOpened?: (
    context: import('@genoffice/api-contract').ApiContext,
    session: SlidesSession,
  ) => void
  onSessionChanged?: (
    context: import('@genoffice/api-contract').ApiContext,
    session: SlidesSession,
  ) => void
  onHistoryChanged?: (
    context: import('@genoffice/api-contract').ApiContext,
    session: SlidesSession,
  ) => void
  onFileMoved?: (
    context: import('@genoffice/api-contract').ApiContext,
    session: SlidesSession,
    oldPath: string,
    newPath: string,
  ) => void | Promise<void>
}

export interface SlidesChartSchemeLabels {
  themeDefault: string
  colorful: string
  colorful2: string
  mono: (index: number) => string
}

export interface SlidesSession {
  resolveMedia?: (opened: OpenedPptx, slidePath: string) => (reference: string) => string | undefined
  deckBroadcastUpdates?: Array<{order: string[]; slides: RenderSlide[]} | null>
  view?: Parameters<typeof setViewSettings>[1]
  path: string
  opened: Awaited<ReturnType<typeof openPptx>>
  fitWidthPx: number
  dirty?: boolean
  metaDirty?: boolean
  metaRev?: number
  opSeq?:number
  opLog?:OpLogEntry[]
  undoStack: SlidesSnapshot[]
  redoStack: SlidesSnapshot[]
  transformPreview?: boolean
  previewRedo?: SlidesSnapshot[]
  historyBatch?: {
    depth: number
    undoStart: number
    before: SlidesSnapshot
  }
  aiSnapshots?: Map<number, SlidesSnapshot>
  masterEdit?: {
    partPath: string
    slide: Slide
    page?: {
      kind: PageMasterKind
      size: { cx: number; cy: number }
      fitWidthPx: number
      pending?: boolean
    }
  } | null
  readOnly?: boolean
  readOnlyAsked?: boolean
}

export interface SlidesSnapshot {
  slides: Slide[]
  entries: Map<string, Uint8Array>
  size: { cx: number; cy: number }
  dirty: boolean
  metaDirty: boolean
}

let nextSlidesAiSnapshotId = 1
const MAX_SLIDES_AI_SNAPSHOTS = 20

interface RendererState {
  context:import('@genoffice/api-contract').ApiContext
  pendingPath: string | null
  newBlank: boolean
  session: SlidesSession | null
  exportDirectory: string | null
  exportPdfPath: string | null
  exportVideoPath: string | null
}

interface ElementClipboard {
  items: ElementClipboardItem[]
  cascade: PasteCascade
  owner: string
  token: string
}

interface SlideClipboard {
  bundles: SlideBundle[]
  pngs?: string[]
}

interface LastSlidePaste {
  afterIndex: number
  undoLength: number
  changedSlides: number[]
}

function asRecord(value: unknown): Record<string, unknown> | null {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) return null
  return value as Record<string, unknown>
}

function copyDefinedFields(
  source: Record<string, unknown>,
  keys: string[],
): Record<string, unknown> {
  const result: Record<string, unknown> = {}
  for (const key of keys) {
    if (source[key] !== undefined) result[key] = source[key]
  }
  return result
}

function normalizeFill(value: unknown): unknown {
  if (typeof value === 'string') return value
  const fill = asRecord(value)
  if (!fill) return null
  if (typeof fill.scheme === 'string') {
    return {
      scheme: fill.scheme,
      ...(typeof fill.lumMod === 'number' ? { lumMod: fill.lumMod } : {}),
      ...(typeof fill.lumOff === 'number' ? { lumOff: fill.lumOff } : {}),
    }
  }
  const gradient = asRecord(fill.gradient)
  if (!gradient) return null
  const stops =
    Array.isArray(gradient.stops) && gradient.stops.length > 0
      ? gradient.stops
      : [
          { pos: 0, color: gradient.from },
          { pos: 1, color: gradient.to },
        ]
  const path =
    gradient.path === 'circle' || gradient.path === 'rect' || gradient.path === 'shape'
      ? gradient.path
      : gradient.radial === true
        ? 'circle'
        : undefined
  const center = asRecord(gradient.center)
  const fillTo =
    typeof center?.x === 'number' && typeof center.y === 'number'
      ? { l: center.x, t: center.y, r: 1 - center.x, b: 1 - center.y }
      : undefined
  return {
    stops,
    ...(path
      ? { path, ...(fillTo ? { fillTo } : {}) }
      : { angle: Math.round(((gradient.angleDeg as number | undefined) ?? 0) * 60000) }),
  }
}

function normalizeStroke(value: unknown): unknown {
  const stroke = asRecord(value)
  if (!stroke) return null
  const gradient = asRecord(stroke.gradient)
  return {
    ...(typeof stroke.color === 'string' ? { color: stroke.color } : {}),
    ...(typeof stroke.widthPt === 'number'
      ? { widthEmu: Math.round(stroke.widthPt * EMU_PER_PT) }
      : {}),
    ...(typeof stroke.dash === 'string' ? { dash: stroke.dash } : {}),
    ...(typeof stroke.cap === 'string' ? { cap: stroke.cap } : {}),
    ...(typeof stroke.join === 'string' ? { join: stroke.join } : {}),
    ...(typeof stroke.compound === 'string' ? { compound: stroke.compound } : {}),
    ...(gradient
      ? {
          gradient: {
            stops: gradient.stops,
            angle: Math.round(((gradient.angleDeg as number | undefined) ?? 0) * 60000),
          },
        }
      : {}),
  }
}

function parsePageUrl(value: unknown): URL {
  try {
    return new URL(typeof value === 'string' ? value : '/', 'http://localhost')
  } catch {
    return new URL('/', 'http://localhost')
  }
}

function mimeFor(path: string): string {
  const extension = extname(path).toLowerCase()
  if (extension === '.jpg' || extension === '.jpeg') return 'image/jpeg'
  if (extension === '.gif') return 'image/gif'
  if (extension === '.svg') return 'image/svg+xml'
  if (extension === '.emf') return 'image/emf'
  if (extension === '.wmf') return 'image/wmf'
  return 'image/png'
}

function toViewGuide(guide: DeckGuide, size: { cx: number; cy: number }): Record<string, unknown> {
  const color = guideColour(guide.inner)
  return {
    axis: guide.orient === 'vert' ? 'v' : 'h',
    pos: guide.pos / (guide.orient === 'vert' ? size.cx : size.cy),
    ...(guide.inner ? { inner: guide.inner } : {}),
    ...(color ? { color: '#' + color } : {}),
    ...(guide.userDrawn === false ? { userDrawn: false } : {}),
  }
}

function toDeckGuide(value: unknown, size: { cx: number; cy: number }): DeckGuide | null {
  const guide = asRecord(value)
  if (
    !guide ||
    (guide.axis !== 'v' && guide.axis !== 'h') ||
    typeof guide.pos !== 'number' ||
    !Number.isFinite(guide.pos)
  ) {
    return null
  }
  const inner = typeof guide.inner === 'string' ? guide.inner : undefined
  const color = guide.color
  const picked =
    typeof color === 'string' &&
    /^#[0-9a-f]{6}$/i.test(color) &&
    color.slice(1).toUpperCase() !== guideColour(inner)
      ? guideColourXml(color)
      : inner
  const axis = guide.axis
  return {
    orient: axis === 'v' ? 'vert' : 'horz',
    pos: Math.min(1, Math.max(0, guide.pos)) * (axis === 'v' ? size.cx : size.cy),
    ...(picked ? { inner: picked } : {}),
    ...(guide.userDrawn === false ? { userDrawn: false } : {}),
  }
}

const preparedFontArchives = new WeakSet<OpenedPptx>()

function prepareFonts(opened: OpenedPptx): void {
  if (preparedFontArchives.has(opened)) return
  try {
    if (registerEmbeddedFonts(listEmbeddedFonts(opened.archive))) resetSlidesFontMetrics()
    const metrics = getSlidesFontMetrics()
    for (const face of listMetafileFonts(opened.archive)) {
      metrics.displayFamily?.({
        fontFamily: face.family,
        fontSizePx: 100,
        bold: face.bold,
        italic: face.italic,
      })
    }
    preparedFontArchives.add(opened)
  } catch {
    // Malformed embedded font data must leave the document usable.
  }
}

function renderPage(session: SlidesSession, index: number, now: Date, slide = session.opened.deck.slides[index]!): RenderSlide {
  return buildRenderSlide(slide, session.opened.deck.size, {
    fitWidthPx: session.fitWidthPx,
    metrics: getSlidesFontMetrics(),
    slideNo: index + 1,
    now,
    media: session.resolveMedia?.(session.opened, slide.path) ?? ((mediaRef) => {
      const path = mediaRef.replace(/^\//, '')
      const bytes = session.opened.archive.readBytes(path)
      return bytes ? 'data:' + mimeFor(path) + ';base64,' + Buffer.from(bytes).toString('base64') : undefined
    }),
  })
}

function renderSlides(session: SlidesSession): RenderSlide[] {
  prepareFonts(session.opened)
  syncDiagramFrames(session.opened)
  const now = new Date()
  return session.opened.deck.slides.map((_, i) => renderPage(session, i, now))
}

function defaultFont(session: SlidesSession): string | undefined {
  try {
    const slidePath = session.opened.archive.readPresentation().slidePaths[0]
    if (!slidePath) return undefined
    const themePath = session.opened.archive.resolveSlideChain(slidePath).themePath
    const themeXml = themePath ? session.opened.archive.readText(themePath) : null
    return themeXml ? parseTheme(themeXml).minorFont : undefined
  } catch {
    return undefined
  }
}

function transitionInfo(slide: Slide): Record<string, unknown> {
  const sound = readSlideTransitionSoundXml(slide.bodySuffix)
  return {
    kind: getSlideTransition(slide),
    ...getSlideTransitionOptions(slide),
    advanceMs: getSlideAdvanceTime(slide),
    ...(sound.kind === 'file'
      ? { sound: { kind: 'file', name: sound.name, loop: sound.loop } }
      : sound.kind === 'stop'
        ? { sound: { kind: 'stop' } }
        : {}),
  }
}

function openResult(session: SlidesSession): Record<string, unknown> {
  return {
    path: session.path,
    slides: renderSlides(session),
    size: { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
    defaultFont: defaultFont(session),
  }
}

function takeSnapshot(session: SlidesSession): SlidesSnapshot {
  return {
    slides: structuredClone(session.opened.deck.slides),
    entries: new Map(session.opened.archive.entries),
    size: { ...session.opened.deck.size },
    dirty: sessionDirty(session),
    metaDirty: session.metaDirty === true,
  }
}

function sessionDirty(session: SlidesSession): boolean {
  return (
    session.dirty === true ||
    session.metaDirty === true ||
    session.opened.deck.slides.some(
      (slide) =>
        slide.structureDirty ||
        (slide.elements ?? []).some((element) => element.dirty || element.dirtyTransform),
    )
  )
}

function stableElementRef(slide: Slide, reference: string): string | null {
  const element = slide.elements.find((candidate) => matchesElementRef(candidate, reference))
  return element ? (elementDurableId(element) ?? element.id) : null
}

function memberPlace(group: SlideElement, memberId: string): number[] | null {
  const children = (group as { children?: SlideElement[] }).children ?? []
  for (let index = 0; index < children.length; index++) {
    const child = children[index]!
    if (child.id === memberId) return [index]
    const below = memberPlace(child, memberId)
    if (below) return [index, ...below]
  }
  return null
}

function applyTextAutofit(
  session: SlidesSession,
  slideIndex: number,
  sourceId: string,
  rendered: RenderSlide | undefined,
): RenderSlide | null {
  if (!rendered) return null
  const slide = session.opened.deck.slides[slideIndex]
  const element = slide?.elements.find((candidate) => candidate.id === sourceId)
  if (
    !slide ||
    !element ||
    !('text' in element) ||
    !element.text ||
    element.text.autofit !== 'resize'
  ) {
    return rendered
  }
  const node = rendered.nodes.find((candidate) => candidate.sourceId === element.id)
  if (!node || (node.type !== 'shape' && node.type !== 'text') || !node.text) return rendered

  const text = node.text
  const height = text.contentHeight + text.insets.t + text.insets.b
  let width = node.box.w
  if (!text.wrap && !text.vert) {
    let left = Infinity
    let right = -Infinity
    for (const line of text.lines) {
      for (const run of line.runs) {
        left = Math.min(left, run.x)
        right = Math.max(right, run.x + run.widthPx)
      }
    }
    const contentWidth = right > left ? right - left : 0
    width = contentWidth + text.insets.l + text.insets.r
  }
  if (Math.abs(height - node.box.h) < 1 && Math.abs(width - node.box.w) < 1) return rendered

  const scale = session.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
  const toEmu = (pixels: number) => Math.max(Math.round((pixels / scale) * EMU_PER_PX_96), 1)
  const align = text.lines[0]?.align
  const shiftX =
    align === 'right' ? node.box.w - width : align === 'center' ? (node.box.w - width) / 2 : 0
  const glue = connectorGlue(slide)
  element.transform = {
    ...element.transform,
    offset: {
      ...element.transform.offset,
      x: element.transform.offset.x + Math.round((shiftX / scale) * EMU_PER_PX_96),
      cx: toEmu(width),
      cy: toEmu(height),
    },
  }
  element.dirtyTransform = true
  followConnectors(slide, glue)
  return (renderSlides(session)[slideIndex] as RenderSlide | undefined) ?? null
}

function restoreSnapshot(session: SlidesSession, snapshot: SlidesSnapshot): void {
  session.opened.deck.slides = structuredClone(snapshot.slides)
  session.opened.deck.size = { ...snapshot.size }
  const entries = session.opened.archive.entries
  entries.clear()
  for (const [path, bytes] of snapshot.entries) entries.set(path, bytes)
  session.dirty = snapshot.dirty
  session.metaDirty = snapshot.metaDirty
  applySavedView(session)
}

function applySavedView(session: SlidesSession): boolean {
  if (session.readOnly || !session.view || !setViewSettings(session.opened, session.view)) return false
  session.metaDirty = true
  session.metaRev = (session.metaRev ?? 0) + 1
  return true
}

function settleStaleHistoryBatch(
  session: SlidesSession,
  context: import('@genoffice/api-contract').ApiContext,
  options: SlidesRuntimeServiceOptions,
): void {
  while (session.historyBatch) {
    const batch = session.historyBatch
    batch.depth -= 1
    if (batch.depth > 0) continue
    session.historyBatch = undefined
    if (session.undoStack.length <= batch.undoStart) continue
    session.undoStack.splice(batch.undoStart)
    session.undoStack.push(batch.before)
    notifyHistory(session, context, options.onHistoryChanged)
    const snapshots = (session.aiSnapshots ??= new Map())
    snapshots.set(nextSlidesAiSnapshotId++, structuredClone(batch.before))
    while (snapshots.size > MAX_SLIDES_AI_SNAPSHOTS) {
      const first = snapshots.keys().next().value
      if (first === undefined) break
      snapshots.delete(first)
    }
  }
}

function notifyHistory(
  session: SlidesSession,
  context: import('@genoffice/api-contract').ApiContext,
  onHistoryChanged?: SlidesRuntimeServiceOptions['onHistoryChanged'],
): void {
  onHistoryChanged?.(context, session)
  if (onHistoryChanged && context.transport === 'electron') return
  context.emit?.('slides:history-changed', {
    canUndo: session.undoStack.length > 0,
    canRedo: session.redoStack.length > 0,
  })
}

function pushSessionHistory(
  session: SlidesSession,
  snapshot: SlidesSnapshot,
  context: import('@genoffice/api-contract').ApiContext,
  options: SlidesRuntimeServiceOptions,
): void {
  session.undoStack.push(snapshot)
  if (session.undoStack.length > 50) session.undoStack.shift()
  session.redoStack = []
  notifyHistory(session, context, options.onHistoryChanged)
  options.onSessionChanged?.(context, session)
}

function transformPayload(
  session: SlidesSession,
  input: Record<string, unknown>,
  slideIndex: number,
  fitWidthPx: number,
  resizeTableGrid = true,
): Record<string, unknown> | null {
  if (typeof input.sourceId !== 'string') return null
  const values = [input.xPx, input.yPx, input.wPx, input.hPx]
  if (!values.every((value) => typeof value === 'number' && Number.isFinite(value))) return null
  const slide = session.opened.deck.slides[slideIndex]
  if (!slide) return null
  const groupId = typeof input.groupId === 'string' ? input.groupId : undefined
  const childId = groupId ? resolveGroupChildId(slide, groupId, input.sourceId) : input.sourceId
  const groupChild = groupId ? findGroupChild(slide, groupId, childId) : null
  if (groupId && !groupChild) return null
  const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
  const scale = fitWidthPx / baseWidthPx
  if (!Number.isFinite(scale) || scale <= 0) return null
  const toEmu = (value: number) => Math.round((value / scale) * EMU_PER_PX_96)
  const [xPx, yPx, wPx, hPx] = values as number[]
  let box: { x: number; y: number; cx: number; cy: number }
  if (groupChild) {
    const { sx, sy, originX, originY } = groupMemberScale(groupChild.grp, groupChild.chain)
    box = {
      x: toEmu(xPx / sx) + originX,
      y: toEmu(yPx / sy) + originY,
      cx: toEmu(wPx / sx),
      cy: toEmu(hPx / sy),
    }
  } else {
    box = { x: toEmu(xPx), y: toEmu(yPx), cx: toEmu(wPx), cy: toEmu(hPx) }
  }
  return {
    op: 'setTransform',
    target: { slide: slideIndex, el: input.sourceId },
    box,
    ...(typeof input.rotationDeg === 'number' ? { rotDeg: input.rotationDeg } : {}),
    ...(groupId ? { group: groupId } : resizeTableGrid ? { resizeTableGrid: true } : {}),
  }
}

function cancelTransformPreview(
  session: SlidesSession,
  context: import('@genoffice/api-contract').ApiContext,
  slideIndex: number,
  options: SlidesRuntimeServiceOptions,
): unknown {
  session.transformPreview = false
  const snapshot = session.undoStack.pop()
  if (snapshot) restoreSnapshot(session, snapshot)
  if (session.previewRedo) session.redoStack = session.previewRedo
  session.previewRedo = undefined
  notifyHistory(session, context, options.onHistoryChanged)
  options.onSessionChanged?.(context, session)
  return renderSlides(session)[slideIndex] ?? null
}

function slideOrder(session: SlidesSession): string[] {
  return session.opened.deck.slides.map((slide) => slide.path)
}

/** Insertions only change new pages and shifted slide-number fields. */
function slideUpdate(session: SlidesSession, before: string[] = [], changed: number[] = []) {
  prepareFonts(session.opened)
  syncDiagramFrames(session.opened)
  const now = new Date()
  const previous = new Map(before.map((path, index) => [path, index]))
  const hasNumber = (element: SlideElement): boolean =>
    element.type === 'group'
      ? element.children.some(hasNumber)
      : 'text' in element && !!element.text?.paragraphs.some((p) => p.runs.some((r) => r.field === 'slidenum'))
  const update = {
    order: slideOrder(session),
    slides: session.opened.deck.slides.flatMap((slide, i) => {
      const old = previous.get(slide.path)
      const renumber = old !== i && [...slide.elements, ...(slide.decorations ?? [])].some(hasNumber)
      return old === undefined || changed.includes(i) || renumber ? [renderPage(session, i, now)] : []
    }),
  }
  // A queued full broadcast for this edit can now send the same incremental payload.
  const pending = session.deckBroadcastUpdates
  if (pending?.length) pending[pending.length - 1] = update
  return update
}

function planSlideMoves(
  count: number,
  indexes: number[],
  insertAt: number,
): Array<{
  from: number
  to: number
}> {
  const selected = [...new Set(indexes)].sort((a, b) => a - b)
  if (selected.length === 0) return []
  const picked = new Set(selected)
  const remaining = Array.from({ length: count }, (_, index) => index).filter(
    (index) => !picked.has(index),
  )
  const destination = insertAt - selected.filter((index) => index < insertAt).length
  const finalOrder = [
    ...remaining.slice(0, destination),
    ...selected,
    ...remaining.slice(destination),
  ]
  const currentOrder = Array.from({ length: count }, (_, index) => index)
  const steps: Array<{ from: number; to: number }> = []
  finalOrder.forEach((slideId, targetIndex) => {
    const from = currentOrder.indexOf(slideId)
    if (from === targetIndex) return
    steps.push({ from, to: targetIndex })
    currentOrder.splice(from, 1)
    currentOrder.splice(targetIndex, 0, slideId)
  })
  return steps
}

function planSlideDuplicates(
  indexes: number[],
): Array<{ duplicate: number } | { from: number; to: number }> {
  const selected = [...new Set(indexes)].sort((a, b) => a - b)
  const last = selected.at(-1)
  if (last === undefined) return []
  const steps: Array<{ duplicate: number } | { from: number; to: number }> = [{ duplicate: last }]
  selected.slice(0, -1).forEach((index, offset) => {
    steps.push({ duplicate: index }, { from: index + 1, to: last + 1 + offset })
  })
  return steps
}

export function registerSlidesRuntimeService(
  core: BackendCore,
  options: SlidesRuntimeServiceOptions,
) {
  const dataDir = options.userDataDir ?? join(tmpdir(), 'genoffice-backend')
  const recovery = new SlidesRecovery(dataDir, options.defaultSaveDir)
  const recent=registerSlidesRecent(core,dataDir)
  const recordRecent=(path:string)=>{options.library.recordRecentFile(path);recent.record(path)}
  const renderers = new Map<string, RendererState>()
  const rendererContexts = new Map<string, import('@genoffice/api-contract').ApiContext>()
  const videoFiles = new Map<number, { owner: string; path: string; file: FileHandle }>()
  const lastSlidePastes = new Map<string, LastSlidePaste>()
  const reuseSources = new Map<string, Awaited<ReturnType<typeof openPptx>>>()
  let nextVideoFileId = 1
  let elementClipboard: ElementClipboard | null = null
  let slideClipboard: SlideClipboard | null = null
  const generatedPages = new Map<string, { owner: string; path: string }>()
  const defaultMetrics = getSlidesFontMetrics

  core.register('slides:create-document', async (request, context) => {
    if (!active(context)) return { ok: false, error: 'slides: sender is not an open presentation' }
    const parsed = parseSlidesCreateDocumentRequest(request)
    if (!parsed) return { ok: false, error: 'slides: invalid create-document request' }
    return runDocumentCreator(options.createDocument, parsed, context)
  })

  const notifyFileOpened = async (
    ctx: import('@genoffice/api-contract').ApiContext,
    path: string,
  ): Promise<string> => {
    const moved = await options.onFileOpened?.(ctx, path)
    return typeof moved === 'string' && moved ? resolve(moved) : path
  }

  const rendererState = (ctx: import('@genoffice/api-contract').ApiContext): RendererState => {
    const key = rendererStateKey(ctx)
    if (key === null) throw new Error('A renderer id is required.')
    const existing = renderers.get(key)
    if (existing) return existing
    const url = parsePageUrl(ctx.meta?.url)
    const created: RendererState = {
      context:ctx,
      pendingPath:
        url.hostname === 'slides' || url.pathname.startsWith('/slides/')
          ? url.searchParams.get('path')
          : null,
      newBlank:
        (url.hostname === 'slides' || url.pathname.startsWith('/slides/')) &&
        url.searchParams.get('new') === '1',
      session: null,
      exportDirectory: null,
      exportPdfPath: null,
      exportVideoPath: null,
    }
    renderers.set(key, created)
    ctx.signal?.addEventListener('abort', () => {
      renderers.delete(key)
      lastSlidePastes.delete(key)
      reuseSources.delete(key)
    }, { once: true })
    return created
  }

  core.paths.observe(function* (){
    for(const path of recent.paths())yield {path,move:(target:string)=>recent.replace(path,target)}
    for(const {context,session} of renderers.values()){
      if(!session?.path||context.transport==='electron')continue
      const path=session.path
      yield {path,move:async (target:string)=>{
        session.path=target
        context.emit?.('slides:renamed',target)
        await recovery.moved(session,path,target)
      }}
    }
  })

  const openPath = async (
    path: string,
    fitWidthPx: number,
    state: RendererState,
    ctx: import('@genoffice/api-contract').ApiContext,
  ): Promise<Record<string, unknown> | null> => {
    if (options.canOpenPath && !options.canOpenPath(ctx, path)) return null
    const preparedPath = options.prepareOpenPath
      ? await options.prepareOpenPath(ctx, path)
      : await preparePresentationForOpen(path, dataDir, ctx)
    if (!preparedPath) return null
    const fullPath = resolve(preparedPath)
    if (!['.pptx', '.potx'].includes(extname(fullPath).toLowerCase())) return null
    const info = await stat(fullPath).catch(() => null)
    if (!info?.isFile()) return null
    const existing = [...(ctx.transport === 'electron' ? options.openSessions?.() ?? [] : [])].find(
      (candidate) => candidate.path && resolve(candidate.path) === fullPath,
    )
    if (existing) {
      state.session = existing
      state.pendingPath = null
      if (!ctx.headlessExport) {
        existing.path = await notifyFileOpened(ctx, fullPath)
        recordRecent(existing.path)
        options.onSessionOpened?.(ctx, existing)
      }
      return openResult(existing)
    }
    const loaded = options.readOpenFile
      ? await options.readOpenFile(ctx, fullPath)
      : await recovery.read(fullPath, ctx)
    const bytes = loaded.bytes
    if (await rejectCompoundPresentation(bytes, ctx)) return null
    await shapedMetricsReady()
    const opened = await openPptx(bytes.length === 0 ? await createBlankPptx() : bytes)
    const session: SlidesSession = {
      path: fullPath,
      opened,
      fitWidthPx: Number.isFinite(fitWidthPx) && fitWidthPx > 0 ? fitWidthPx : 1280,
      dirty: false,
      undoStack: [],
      redoStack: [],
      transformPreview: false,
      ...(loaded.recovered ? { metaDirty: true } : {}),
    }
    state.session = session
    state.pendingPath = null
    if (!ctx.headlessExport) {
      session.path = await notifyFileOpened(ctx, fullPath)
      recordRecent(session.path)
      options.onSessionOpened?.(ctx, session)
    }
    return openResult(session)
  }

  const active = (ctx: import('@genoffice/api-contract').ApiContext): SlidesSession | null => {
    const key = rendererStateKey(ctx)
    if (key && !rendererContexts.has(key)) {
      rendererContexts.set(key, ctx)
      ctx.signal?.addEventListener('abort', () => rendererContexts.delete(key), { once: true })
    }
    const sharedSession = options.getSession?.(ctx)
    return sharedSession === undefined ? rendererState(ctx).session : sharedSession
  }

  registerSlidesFontService(core, {
    userDataDir: options.userDataDir ?? join(tmpdir(), 'genoffice-backend'),
    store: options.fontStore,
    opened: (context) => active(context)?.opened,
    changed: (context) => {
      options.onFontsChanged?.(context)
      for (const rendererContext of rendererContexts.values()) {
        const session = active(rendererContext)
        if (!session) continue
        rendererContext.emit?.('slides:deck-changed', {
          slides: renderSlides(session),
          size: { ...session.opened.deck.size },
        })
      }
    },
  })

  const chartColorSchemes = (session: SlidesSession) => {
    const fallbackAccents = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']
    let accents = fallbackAccents
    const firstSlide = session.opened.deck.slides[0]
    if (firstSlide) {
      try {
        const themePath = session.opened.archive.resolveSlideChain(firstSlide.path).themePath
        const themeXml = themePath ? session.opened.archive.readText(themePath) : null
        const colors = themeXml ? parseTheme(themeXml).colors : undefined
        const found = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
          .map((key) => colors?.[key])
          .filter((color): color is string => !!color)
        if (found.length >= 3) accents = found
      } catch {
        accents = fallbackAccents
      }
    }
    const mix = (color: string, target: number, ratio: number): string => {
      const match = /^#?([0-9a-f]{6})$/i.exec(color)
      if (!match) return color
      const value = Number.parseInt(match[1]!, 16)
      const channel = (component: number) => Math.round(component + (target - component) * ratio)
      const red = channel((value >> 16) & 255)
      const green = channel((value >> 8) & 255)
      const blue = channel(value & 255)
      return `#${((red << 16) | (green << 8) | blue).toString(16).padStart(6, '0').toUpperCase()}`
    }
    const labels = options.chartSchemeLabels?.() ?? {
      themeDefault: 'Theme Default',
      colorful: 'Colorful',
      colorful2: 'Colorful 2',
      mono: (index: number) => `Monochromatic ${index}`,
    }
    const rotated = [...accents.slice(3), ...accents.slice(0, 3)]
    const monochrome = (color: string) => [
      mix(color, 0, 0.25),
      color,
      mix(color, 255, 0.25),
      mix(color, 255, 0.45),
      mix(color, 255, 0.65),
    ]
    return [
      { key: 'default', label: labels.themeDefault, colors: [] },
      { key: 'colorful', label: labels.colorful, colors: accents },
      { key: 'colorful2', label: labels.colorful2, colors: rotated },
      ...accents.map((color, index) => ({
        key: `mono-accent${index + 1}`,
        label: labels.mono(index + 1),
        colors: monochrome(color),
      })),
    ]
  }

  const elementAtAnyDepth = (elements: SlideElement[], id: string): SlideElement | undefined => {
    for (const element of elements) {
      if (element.id === id) return element
      if (element.type === 'group') {
        const nested = elementAtAnyDepth((element as GroupElement).children, id)
        if (nested) return nested
      }
    }
    return undefined
  }

  const runSessionTxn = (
    session: SlidesSession,
    context: import('@genoffice/api-contract').ApiContext,
    request: Parameters<typeof runTxn>[1],
  ): ReturnType<typeof runTxn> => {
    if (session.readOnly || options.canEdit?.(context) === false) {
      return {
        applied: false,
        failures: request.ops.map((op, index) => ({
          index,
          op,
          error: 'The presentation is read-only.',
        })),
      }
    }
    const snapshot = takeSnapshot(session)
    const result = runTxn(session.opened, request)
    if (result.applied && !request.dryRun) {
      pushSessionHistory(session, snapshot, context, options)
      session.dirty = true
    }
    return result
  }

  registerSlidesObjectService(core, {
    session: active,
    transact: runSessionTxn,
    render: renderSlides,
    canEdit: options.canEdit,
    preview: options.objectPreview,
    labels: options.objectLabels,
  })

  const linked = registerSlidesLinkedService(core, {
    session: active,
    sessions: () =>
      options.openSessions?.() ?? [...renderers.values()].flatMap((state) => state.session ?? []),
    render: renderSlides,
    transact: runSessionTxn,
    presenterId: options.presenterId,
    prepare: options.prepareLinkedSession,
    labels: options.linkedLabels,
    notify: (session, context) => {
      const payload = { slides: renderSlides(session), size: { ...session.opened.deck.size } }
      for (const current of rendererContexts.values()) {
        if (active(current) === session) current.emit?.('slides:deck-changed', payload)
      }
      if (![...rendererContexts.values()].includes(context))
        context.emit?.('slides:deck-changed', payload)
    },
  })

  const elementClipboardItems = (
    session: SlidesSession,
    op: Record<string, unknown>,
  ): ElementClipboardItem[] => {
    const slideIndex = op.slideIndex
    const sourceIds = Array.isArray(op.sourceIds)
      ? op.sourceIds.filter((id): id is string => typeof id === 'string')
      : []
    const slide = typeof slideIndex === 'number' ? session.opened.deck.slides[slideIndex] : null
    if (!slide) return []
    if (typeof op.groupId === 'string') {
      const picked = sourceIds.flatMap(
        (id) => findGroupChild(slide, op.groupId as string, id) ?? [],
      )
      return picked
        .filter(
          (member) =>
            !picked.some((other) => other !== member && member.chain.includes(other.child)),
        )
        .flatMap(
          (member) =>
            copyGroupMemberData(session.opened, slide, op.groupId as string, member.child.id) ?? [],
        )
    }
    return sourceIds
      .map((id) => slide.elements.find((element) => element.id === id))
      .filter((element): element is SlideElement => !!element)
      .map((element) => copyElementData(session.opened, slide, element))
  }

  const pastedElements = (
    session: SlidesSession,
    slideIndex: number,
    result: ReturnType<typeof runTxn>,
  ): Record<string, unknown> | null => {
    const record = result.records?.[0]
    const slide = renderSlides(session)[slideIndex]
    if (!slide || !record?.created) return null
    const groupId = (record.after as { group?: string } | undefined)?.group
    return { slide, sourceIds: record.created, ...(groupId ? { groupId } : {}) }
  }

  const performSlidePaste = (
    session: SlidesSession,
    context: import('@genoffice/api-contract').ApiContext,
    op: Record<string, unknown>,
    clip: SlideClipboard,
    before = slideOrder(session),
    restored: number[] = [],
  ): Record<string, unknown> | null => {
    const afterIndex = op.afterIndex
    const fitWidthPx = op.fitWidthPx
    const mode = op.mode ?? 'theme'
    if (
      typeof afterIndex !== 'number' ||
      !Number.isFinite(afterIndex) ||
      typeof fitWidthPx !== 'number' ||
      !Number.isFinite(fitWidthPx) ||
      fitWidthPx <= 0 ||
      (mode !== 'source' && mode !== 'theme' && mode !== 'picture') ||
      (mode === 'picture' && !clip.pngs)
    ) {
      return null
    }
    const picture = mode === 'picture'
    const result = runSessionTxn(session, context, {
      ops: clip.bundles.map((bundle, index) => ({
        op: 'pasteSlide' as const,
        afterIndex: picture ? afterIndex : afterIndex + index,
        mode,
        ...(picture ? { png: clip.pngs![index] } : { bundle }),
      })),
    })
    if (!result.applied) return null
    const first = result.records?.[0]
    const index = (first?.after as { index?: number } | undefined)?.index
    if (typeof index !== 'number') return null
    session.fitWidthPx = fitWidthPx
    session.metaDirty = true
    const created = result.records?.flatMap((record) => record.created ?? []) ?? []
    return {
      ...slideUpdate(session, before, [...restored, ...Array.from({ length: picture ? 1 : clip.bundles.length }, (_, j) => index + j)]),
      index,
      count: picture ? 0 : clip.bundles.length,
      ...(created.length ? { sourceIds: created } : {}),
    }
  }

  core.register('slides:copy-elements', (params, context) => {
    const session = active(context)
    const op = asRecord(params)
    const owner = rendererStateKey(context)
    if (!session || !op || !owner) return 0
    const items = elementClipboardItems(session, op)
    if (items.length) {
      const slideIndex = typeof op.slideIndex === 'number' ? op.slideIndex : -1
      slideClipboard = null
      elementClipboard = {
        items,
        cascade: newPasteCascade(op.cut === true ? null : pageKey(owner, slideIndex)),
        owner,
        token: typeof op.clipboardToken === 'string' ? op.clipboardToken : randomUUID(),
      }
      context.clipboard?.writeBuffer(
        'io.genoffice.slides.elements',
        Buffer.from(elementClipboard.token),
      )
    }
    return items.length
  })

  core.register('slides:copy-elements-image', (params, context) => {
    const values = Array.isArray(params) ? params : [params]
    const token = values[0]
    const pngBase64 = values[1]
    const clip = elementClipboard
    const owner = rendererStateKey(context)
    if (
      typeof token !== 'string' ||
      typeof pngBase64 !== 'string' ||
      !clip ||
      clip.owner !== owner ||
      clip.token !== token ||
      context.clipboard?.hasElementMarker(token) !== true
    ) {
      return false
    }
    return context.clipboard.writePngWithElementMarker(
      token,
      new Uint8Array(Buffer.from(pngBase64, 'base64')),
    )
  })

  core.register('slides:paste-elements', (params, context) => {
    const session = active(context)
    const op = asRecord(params)
    const clip = elementClipboard
    const owner = rendererStateKey(context)
    if (
      !session ||
      !op ||
      !clip?.items.length ||
      !owner ||
      typeof op.slideIndex !== 'number' ||
      !session.opened.deck.slides[op.slideIndex] ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0
    ) {
      return null
    }
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const target = pageKey(owner, op.slideIndex)
    const shift = Math.round((pasteShiftPx(clip.cascade, target) / scale) * EMU_PER_PX_96)
    const result = runSessionTxn(session, context, {
      ops: [
        {
          op: 'pasteElements',
          target: { slide: op.slideIndex },
          items: clip.items,
          dx: shift,
          dy: shift,
        },
      ],
    })
    if (!result.applied) return null
    recordPaste(clip.cascade, target)
    session.fitWidthPx = op.fitWidthPx
    return pastedElements(session, op.slideIndex, result)
  })

  core.register('slides:duplicate-elements', (params, context) => {
    const session = active(context)
    const op = asRecord(params)
    if (
      !session ||
      !op ||
      typeof op.slideIndex !== 'number' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      typeof op.dxPx !== 'number' ||
      !Number.isFinite(op.dxPx) ||
      typeof op.dyPx !== 'number' ||
      !Number.isFinite(op.dyPx)
    ) {
      return null
    }
    const items = elementClipboardItems(session, op)
    if (!items.length) return null
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const result = runSessionTxn(session, context, {
      ops: [
        {
          op: 'pasteElements',
          target: { slide: op.slideIndex },
          items,
          dx: Math.round((op.dxPx / scale) * EMU_PER_PX_96),
          dy: Math.round((op.dyPx / scale) * EMU_PER_PX_96),
          ...(typeof op.groupId === 'string' ? { group: op.groupId } : {}),
        },
      ],
    })
    if (!result.applied) return null
    session.fitWidthPx = op.fitWidthPx
    return pastedElements(session, op.slideIndex, result)
  })

  core.register('slides:copy-slides', (params, context) => {
    const session = active(context)
    const op = asRecord(params)
    const indexes = Array.isArray(op?.slideIndexes)
      ? op.slideIndexes.filter((index): index is number => typeof index === 'number')
      : []
    if (!session || indexes.length === 0) return false
    const bundles: SlideBundle[] = []
    for (const index of indexes) {
      const bundle = copySlide(session.opened, index)
      if (!bundle) return false
      bundles.push(bundle)
    }
    const pngs =
      Array.isArray(op?.pngs) &&
      op.pngs.length === bundles.length &&
      op.pngs.every((png) => typeof png === 'string')
        ? (op.pngs as string[])
        : undefined
    elementClipboard = null
    slideClipboard = { bundles, ...(pngs ? { pngs } : {}) }
    context.clipboard?.writeBuffer('io.genoffice.slides.slide', Buffer.from('1'))
    return true
  })

  core.register(
    'slides:has-slide-clipboard',
    (_params, context) =>
      slideClipboard !== null &&
      (!context.clipboard || context.clipboard.readBuffer('io.genoffice.slides.slide').length > 0),
  )

  core.register('slides:reuse-pick', async (params, context) => {
    const owner = rendererStateKey(context)
    const fitWidthPx =
      typeof params === 'number' && Number.isFinite(params) && params > 0 ? params : 1280
    if (!owner || !context.dialog) return null
    const selection = await context.dialog.showOpenDialog({
      title: 'Reuse slides from presentation',
      properties: ['openFile'],
      filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    try {
      const opened = await openPptx(new Uint8Array(await readFile(path)))
      if (opened.deck.slides.length === 0) return { path, slides: [] }
      reuseSources.set(owner, opened)
      const sourceSession: SlidesSession = {
        path,
        opened,
        fitWidthPx,
        dirty: false,
        undoStack: [],
        redoStack: [],
      }
      return { path, slides: renderSlides(sourceSession) }
    } catch {
      return { path, slides: [] }
    }
  })

  core.register('slides:reuse-close', (_params, context) => {
    const owner = rendererStateKey(context)
    if (owner) reuseSources.delete(owner)
  })

  core.register('slides:reuse-insert', (params, context) => {
    const session = active(context)
    const owner = rendererStateKey(context)
    const source = owner ? reuseSources.get(owner) : undefined
    const op = asRecord(params)
    const indexes = Array.isArray(op?.slideIndexes)
      ? op.slideIndexes.filter((index): index is number => typeof index === 'number')
      : []
    if (
      !session ||
      !source ||
      !op ||
      typeof op.afterIndex !== 'number' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      indexes.length === 0
    ) {
      return null
    }
    const bundles: SlideBundle[] = []
    for (const index of indexes) {
      const bundle = copySlide(source, index)
      if (!bundle) return null
      bundles.push(bundle)
    }
    const result = performSlidePaste(
      session,
      context,
      {
        afterIndex: op.afterIndex,
        fitWidthPx: op.fitWidthPx,
        mode: op.keepSource === true ? 'source' : 'theme',
      },
      { bundles },
    )
    return result
  })

  core.register('slides:paste-slide', (params, context) => {
    const session = active(context)
    if (!session || !slideClipboard) return null
    const op = asRecord(params)
    if (!op) return null
    const result = performSlidePaste(session, context, op, slideClipboard)
    if (!result) return null
    const values = asRecord(result)!
    const afterIndex = typeof op.afterIndex === 'number' ? op.afterIndex : 0
    lastSlidePastes.set(rendererStateKey(context) ?? '', {
      afterIndex,
      undoLength: session.undoStack.length,
      changedSlides: op.mode === 'picture' ? [Number(values.index)] : [],
    })
    return result
  })

  core.register('slides:repaste-slide', (params, context) => {
    const session = active(context)
    const op = asRecord(params)
    const owner = rendererStateKey(context)
    const last = owner ? lastSlidePastes.get(owner) : undefined
    if (!session || !op || !slideClipboard || !owner || !last) return null
    if (session.undoStack.length !== last.undoLength) return null
    const snapshot = session.undoStack.pop()
    if (!snapshot) return null
    const previous = takeSnapshot(session)
    const before = slideOrder(session)
    restoreSnapshot(session, snapshot)
    const result = performSlidePaste(
      session,
      context,
      { ...op, afterIndex: last.afterIndex },
      slideClipboard,
      before,
      last.changedSlides,
    )
    if (!result) {
      restoreSnapshot(session, previous)
      session.undoStack.push(snapshot)
      return null
    }
    last.undoLength = session.undoStack.length
    last.changedSlides = op.mode === 'picture' ? [Number(asRecord(result)?.index)] : []
    return result
  })

  const ownsSlideClipboard = (context: import('@genoffice/api-contract').ApiContext): boolean =>
    slideClipboard !== null &&
    (!context.clipboard || context.clipboard.readBuffer('io.genoffice.slides.slide').length > 0)
  const ownsElementClipboard = (context: import('@genoffice/api-contract').ApiContext): boolean =>
    elementClipboard !== null &&
    (!context.clipboard || context.clipboard.hasElementMarker(elementClipboard.token))

  core.register('slides:clipboard-contents', (_params, context) => {
    const image = context.clipboard?.readImagePng() !== null && context.clipboard !== undefined
    const text = (context.clipboard?.readText() ?? '').trim().length > 0
    return {
      source: ownsSlideClipboard(context)
        ? 'slide'
        : ownsElementClipboard(context)
          ? 'elements'
          : 'external',
      image,
      text,
    }
  })

  core.register('slides:clipboard-external', (params, context) => {
    const only = params === 'image' || params === 'text' ? params : undefined
    if (!only && ownsSlideClipboard(context)) return { kind: 'slide' }
    if (!only && ownsElementClipboard(context)) return { kind: 'internal' }
    if (only !== 'text') {
      const image = context.clipboard?.readImagePng()
      if (image?.length)
        return { kind: 'image', base64: Buffer.from(image).toString('base64'), ext: 'png' }
    }
    if (only !== 'image') {
      const text = context.clipboard?.readText() ?? ''
      if (text.trim()) return { kind: 'text', text }
    }
    return { kind: 'none' }
  })

  core.register('slides:clipboard-probe', (_params, context) => {
    if (ownsSlideClipboard(context) || ownsElementClipboard(context)) return true
    if (context.clipboard) {
      if (context.clipboard.availableFormats().some((format) => format.startsWith('image/')))
        return true
      return context.clipboard.readText().trim().length > 0
    }
    return options.clipboardProbe?.() === true
  })

  const masterSize = (session: SlidesSession) =>
    session.masterEdit?.page?.size ?? session.opened.deck.size

  const renderMasterSlide = (session: SlidesSession): RenderSlide | null => {
    const master = session.masterEdit
    if (!master) return null
    return buildRenderSlide(master.slide, masterSize(session), {
      fitWidthPx: master.page?.fitWidthPx ?? session.fitWidthPx,
      media: (mediaRef) => {
        const path = mediaRef.replace(/^\//, '')
        const bytes = session.opened.archive.readBytes(path)
        return bytes
          ? 'data:' + mimeFor(path) + ';base64,' + Buffer.from(bytes).toString('base64')
          : undefined
      },
    })
  }

  const masterTransaction = (
    session: SlidesSession,
    context: import('@genoffice/api-contract').ApiContext,
    operation: Parameters<typeof runTxn>[1]['ops'][number],
  ): ReturnType<typeof runTxn> | null => {
    const master = session.masterEdit
    if (!master) return null
    const request = {
      ops: [operation],
      parts: new Map([[master.partPath, master.slide]]),
    }
    if (!master.page?.pending) {
      if (!session.transformPreview) return runSessionTxn(session, context, request)
      if (session.readOnly || options.canEdit?.(context) === false) {
        return runSessionTxn(session, context, request)
      }
      const result = runTxn(session.opened, request)
      if (result.applied) {
        session.dirty = true
        options.onSessionChanged?.(context, session)
      }
      return result
    }
    if (session.readOnly || options.canEdit?.(context) === false) {
      return runSessionTxn(session, context, request)
    }

    const entries = session.opened.archive.entries as Map<string, Uint8Array>
    const entriesBefore = new Map(entries)
    const before = takeSnapshot(session)
    const ensuredPath = ensurePageMaster(session.opened.archive, master.page.kind)
    if (!ensuredPath || ensuredPath !== master.partPath) {
      entries.clear()
      for (const [path, bytes] of entriesBefore) entries.set(path, bytes)
      return null
    }
    const result = runTxn(session.opened, request)
    if (!result.applied) {
      entries.clear()
      for (const [path, bytes] of entriesBefore) entries.set(path, bytes)
      return result
    }
    master.page.pending = false
    session.dirty = true
    if (!session.transformPreview) {
      pushSessionHistory(session, before, context, options)
    } else {
      options.onSessionChanged?.(context, session)
    }
    return result
  }

  const enterPageMaster = (
    session: SlidesSession,
    kind: PageMasterKind,
    fitWidthPx: number,
  ): Record<string, unknown> | null => {
    const archive = session.opened.archive
    let partPath = pageMasterPath(archive, kind)
    let pending = false
    if (!partPath) {
      const entries = archive.entries as Map<string, Uint8Array>
      const before = new Map(entries)
      partPath = ensurePageMaster(archive, kind)
      pending = true
      if (partPath) {
        const slide = parseMasterPart(archive, partPath)
        entries.clear()
        for (const [path, bytes] of before) entries.set(path, bytes)
        if (!slide) return null
        session.masterEdit = {
          partPath,
          slide,
          page: { kind, size: notesPageSize(archive), fitWidthPx, pending },
        }
        const rendered = renderMasterSlide(session)
        return rendered
          ? { view: kind, items: [{ partPath, kind: 'master', name: '', slide: rendered }] }
          : null
      }
      entries.clear()
      for (const [path, bytes] of before) entries.set(path, bytes)
      return null
    }
    const slide = parseMasterPart(archive, partPath)
    if (!slide) return null
    session.masterEdit = {
      partPath,
      slide,
      page: { kind, size: notesPageSize(archive), fitWidthPx, pending },
    }
    const rendered = renderMasterSlide(session)
    return rendered
      ? { view: kind, items: [{ partPath, kind: 'master', name: '', slide: rendered }] }
      : null
  }

  const partGuides = (session: SlidesSession, partPath: string | undefined): unknown[] => {
    const kind = partPath?.includes('/slideLayouts/')
      ? 'layout'
      : partPath?.includes('/slideMasters/')
        ? 'master'
        : null
    if (!partPath || !kind) return []
    return parsePartGuides(session.opened.archive.readText(partPath), kind).map((guide) =>
      toViewGuide(guide, session.opened.deck.size),
    )
  }

  const insertSlideElement = (
    session: SlidesSession,
    context: import('@genoffice/api-contract').ApiContext,
    slideIndex: number,
    fitWidthPx: number,
    operation: Parameters<typeof runTxn>[1]['ops'][number],
  ): { slide: unknown; sourceId: string } | null => {
    const result = runSessionTxn(session, context, { ops: [operation] })
    const sourceId = result.records?.[0]?.created?.[0]
    if (!result.applied || !sourceId) return null
    session.fitWidthPx = fitWidthPx
    const slide = renderSlides(session)[slideIndex]
    return slide ? { slide, sourceId } : null
  }

  const aiSettingsPath = join(options.userDataDir ?? options.defaultSaveDir(), 'ai-settings.json')
  const mediaRoots = (context: import('@genoffice/api-contract').ApiContext): string[] =>
    documentMediaRoots(active(context)?.path, join(tmpdir(), 'genoffice-pasted'))

  core.register('ai:generate-image', (params, context) => {
    const input = asRecord(params) ?? {}
    return generateImageTool(
      aiSettingsPath,
      {
        prompt: String(input.prompt ?? ''),
        model: input.model ? String(input.model) : undefined,
        referenceImageUrls: Array.isArray(input.referenceImageUrls)
          ? input.referenceImageUrls.map(String)
          : undefined,
        aspectRatio: input.aspectRatio ? String(input.aspectRatio) : undefined,
        imageSize: input.imageSize ? String(input.imageSize) : undefined,
        transparentBackground: input.transparentBackground === true,
      },
      { mediaRoots: mediaRoots(context), notLoggedInError: options.mediaLoginError?.() },
    )
  })

  core.register('ai:analyze-media', (params, context) => {
    const input = asRecord(params) ?? {}
    return analyzeMediaTool(
      aiSettingsPath,
      {
        mediaUrls: Array.isArray(input.mediaUrls) ? input.mediaUrls.map(String) : [],
        requirements: String(input.requirements ?? ''),
      },
      { mediaRoots: mediaRoots(context), notLoggedInError: options.mediaLoginError?.() },
    )
  })

  const aiPictureBytes = async (input: Record<string, unknown>) => {
    if (typeof input.base64 === 'string') {
      const bytes = Buffer.from(input.base64, 'base64')
      if (!bytes.length) return null
      const ext = String(input.ext ?? '')
        .toLowerCase()
        .replace(/^jpeg$/, 'jpg')
      if (ext === 'png' || ext === 'jpg' || ext === 'gif') return { bytes, ext }
      const png = await options.imageToPng?.(bytes)
      return png?.length ? { bytes: Buffer.from(png), ext: 'png' } : null
    }
    const response = await fetchRemoteImage(String(input.url))
    if (!response?.ok) return null
    const bytes = Buffer.from(await readBodyCapped(response, MAX_REMOTE_IMAGE_BYTES))
    const ext = rasterImageExt(bytes)
    return ext ? { bytes, ext } : null
  }

  core.register('slides:image-thumbs', async (params) => {
    const urls = Array.isArray(params) ? params.slice(0, 8) : []
    return Promise.all(
      urls.map(async (candidate) => {
        try {
          if (typeof candidate !== 'string') return null
          const response = await fetchRemoteImage(candidate)
          if (!response?.ok) return null
          const bytes = await readBodyCapped(response, MAX_REMOTE_IMAGE_BYTES)
          const size = imageSizeFromBytes(bytes)
          if (!size || size.w * size.h > 40_000_000) return null
          return (await options.imageThumbnail?.(bytes, 512)) ?? null
        } catch {
          return null
        }
      }),
    )
  })

  core.register('ai:insert-image-url', async (params, context) => {
    const session = active(context)
    const input = asRecord(params)
    if (
      !session ||
      typeof input?.slideIndex !== 'number' ||
      !Number.isInteger(input.slideIndex) ||
      !session.opened.deck.slides[input.slideIndex] ||
      typeof input.fitWidthPx !== 'number' ||
      !Number.isFinite(input.fitWidthPx) ||
      input.fitWidthPx <= 0 ||
      ![input.xPx, input.yPx, input.wPx, input.hPx].every(
        (value) => typeof value === 'number' && Number.isFinite(value),
      ) ||
      session.readOnly ||
      options.canEdit?.(context) === false
    )
      return null
    const slideIndex = input.slideIndex
    const originalSlide = session.opened.deck.slides[slideIndex]
    try {
      const image = await aiPictureBytes(input)
      if (
        !image ||
        context.signal?.aborted ||
        active(context) !== session ||
        session.opened.deck.slides[slideIndex] !== originalSlide ||
        session.readOnly ||
        options.canEdit?.(context) === false
      )
        return null
      const before = takeSnapshot(session)
      const scale = input.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
      const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
      const result = runTxn(session.opened, {
        ops: [
          {
            op: 'addPicture',
            target: { slide: slideIndex },
            bytes: image.bytes,
            ext: image.ext,
            offset: {
              x: toEmu(input.xPx as number),
              y: toEmu(input.yPx as number),
              cx: Math.max(1, toEmu(input.wPx as number)),
              cy: Math.max(1, toEmu(input.hPx as number)),
            },
          },
        ],
      })
      const sourceId = result.records?.[0]?.created?.[0]
      if (!result.applied || !sourceId) return null
      const natural = imageSizeFromBytes(image.bytes)
      const crop = natural
        ? coverCropFractions(natural.w, natural.h, input.wPx as number, input.hPx as number)
        : null
      if (crop) {
        const cropped = runTxn(session.opened, {
          ops: [
            {
              op: 'setPictureSrcRect',
              target: { slide: slideIndex, el: sourceId },
              srcRect: crop,
            },
          ],
        })
        if (!cropped.applied) {
          restoreSnapshot(session, before)
          return null
        }
      }
      pushSessionHistory(session, before, context, options)
      session.dirty = true
      session.fitWidthPx = input.fitWidthPx
      const slide = renderSlides(session)[slideIndex]
      return slide ? { slide, sourceId } : null
    } catch {
      return null
    }
  })

  core.register('ai:replace-picture-url', async (params, context) => {
    const session = active(context)
    const input = asRecord(params)
    if (!session || typeof input?.slideIndex !== 'number' || typeof input.sourceId !== 'string')
      return null
    const slideIndex = input.slideIndex
    const originalSlide = session.opened.deck.slides[slideIndex]
    const picture = originalSlide?.elements.find((element) =>
      matchesElementRef(element, input.sourceId as string),
    )
    if (picture?.type !== 'picture' || session.readOnly || options.canEdit?.(context) === false)
      return null
    try {
      const image = await aiPictureBytes(input)
      if (
        !image ||
        context.signal?.aborted ||
        active(context) !== session ||
        session.opened.deck.slides[slideIndex] !== originalSlide
      )
        return null
      const natural = imageSizeFromBytes(image.bytes)
      const frame = picture.transform?.offset
      const crop =
        !input.keepSrcRect && natural && frame
          ? coverCropFractions(natural.w, natural.h, frame.cx, frame.cy)
          : null
      const ops: Parameters<typeof runTxn>[1]['ops'] = [
        {
          op: 'replacePicture',
          target: { slide: slideIndex, el: picture.id },
          bytes: image.bytes,
          ext: image.ext,
          ...(input.keepSrcRect === true ? { keepSrcRect: true } : {}),
        },
      ]
      if (crop)
        ops.push({
          op: 'setPictureSrcRect',
          target: { slide: slideIndex, el: picture.id },
          srcRect: crop,
        })
      const result = runSessionTxn(session, context, { ops })
      return result.applied ? (renderSlides(session)[slideIndex] ?? null) : null
    } catch {
      return null
    }
  })

  const previewableSlideEdit = (
    session: SlidesSession,
    context: import('@genoffice/api-contract').ApiContext,
    slideIndex: number,
    operation: Parameters<typeof runTxn>[1]['ops'][number],
    preview: boolean,
  ): unknown | null => {
    if (session.readOnly || options.canEdit?.(context) === false) return null
    const wasPreview = session.transformPreview === true
    const firstPreview = preview && !wasPreview
    if (firstPreview) {
      const validation = runTxn(session.opened, { dryRun: true, ops: [operation] })
      if (validation.failures?.length) return null
      session.previewRedo = session.redoStack
      pushSessionHistory(session, takeSnapshot(session), context, options)
      session.transformPreview = true
    }
    const result =
      preview || wasPreview
        ? runTxn(session.opened, { ops: [operation] })
        : runSessionTxn(session, context, { ops: [operation] })
    if (result.failures?.length || (firstPreview && !result.applied)) {
      if (session.transformPreview) {
        cancelTransformPreview(session, context, slideIndex, options)
      }
      return null
    }
    if (preview) {
      if (result.applied) {
        session.dirty = true
        options.onSessionChanged?.(context, session)
      }
      return renderSlides(session)[slideIndex] ?? null
    }
    if (wasPreview) {
      session.transformPreview = false
      session.previewRedo = undefined
      session.dirty = true
      notifyHistory(session, context, options.onHistoryChanged)
      options.onSessionChanged?.(context, session)
      return renderSlides(session)[slideIndex] ?? null
    }
    return result.applied ? (renderSlides(session)[slideIndex] ?? null) : null
  }

  const applySectionOp = (
    session: SlidesSession,
    context: import('@genoffice/api-contract').ApiContext,
    op: Record<string, unknown>,
  ): unknown | null => {
    const result = runSessionTxn(session, context, {
      ops: [op as Parameters<typeof runTxn>[1]['ops'][number]],
    })
    if (!result.applied) return null
    return result.records?.[0]?.after ?? null
  }

  core.register('slides:consume-pending-open', async (params, ctx) => {
    const state = rendererState(ctx)
    const fitWidthPx = typeof params === 'number' ? params : 1280
    if (ctx.transport === 'electron' && typeof ctx.senderId === 'number') {
      state.pendingPath = options.consumePendingPath?.(ctx.senderId) ?? state.pendingPath
    }
    if (state.pendingPath) {
      const path = state.pendingPath
      // A rejected import is consumed. Keep the path on parse errors for a renderer reload.
      const result = await openPath(path, fitWidthPx, state, ctx)
      if (state.pendingPath === path) state.pendingPath = null
      return result
    }
    const mounted = active(ctx)
    if (mounted) {
      mounted.fitWidthPx = fitWidthPx
      return openResult(mounted)
    }
    if (state.newBlank) {
      state.newBlank = false
      state.session = {
        path: '',
        opened: await openPptx(await createBlankPptx()),
        fitWidthPx,
        dirty: false,
        undoStack: [],
        redoStack: [],
        transformPreview: false,
      }
      options.onSessionOpened?.(ctx, state.session)
      return openResult(state.session)
    }
    return null
  })

  core.register('slides:open-path', async (params, ctx) => {
    const values = Array.isArray(params) ? params : []
    if (typeof values[0] !== 'string') return null
    return openPath(
      values[0],
      typeof values[1] === 'number' ? values[1] : 1280,
      rendererState(ctx),
      ctx,
    )
  })

  const moveOpenDeck = async (
    ctx: import('@genoffice/api-contract').ApiContext,
    target: (from: string) => string | null,
  ): Promise<{ ok: true; path: string } | { ok: false; error: string }> => {
    const session = active(ctx)
    const from = session?.path
    const sourceInfo = from ? await stat(from, { bigint: true }).catch(() => null) : null
    if (!session || !from || !sourceInfo?.isFile()) return { ok: false, error: 'missing' }
    const to = target(from)
    if (!to) return { ok: false, error: 'badName' }
    if (to === from) return { ok: true, path: from }
    const targetInfo = await stat(to, { bigint: true }).catch(() => null)
    if (
      targetInfo &&
      (!sourceInfo.ino || targetInfo.dev !== sourceInfo.dev || targetInfo.ino !== sourceInfo.ino)
    ) {
      return { ok: false, error: 'exists' }
    }
    try {
      await moveFile(from, to)
    } catch {
      return { ok: false, error: 'failed' }
    }
    session.path = to
    await recovery.moved(session, from, to)
    options.library.replaceRecentFile(from, to)
    await core.paths.moved(from,to)
    if (options.onFileMoved) await options.onFileMoved(ctx, session, from, to)
    if(!options.onFileMoved || ctx.transport!=='electron')ctx.emit?.('slides:renamed',to)
    return { ok: true, path: to }
  }

  core.register('slides:rename-file', (params, ctx) =>
    moveOpenDeck(ctx, (from) =>
      typeof params === 'string' ? renamedDeckPath(from, params) : null,
    ),
  )
  core.register('slides:move-file', async (_params, ctx) => {
    const from = active(ctx)?.path
    if (!from || !ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: 'Move presentation',
      defaultPath: dirname(from),
      properties: ['openDirectory', 'createDirectory'],
    })
    const directory = selection.filePaths[0]
    if (selection.canceled || !directory) return null
    return moveOpenDeck(ctx, (path) => join(directory, basename(path)))
  })

  core.register('slides:new-blank', async (params, ctx) => {
    const state = rendererState(ctx)
    const values = Array.isArray(params) ? params : [params]
    const fitWidthPx = typeof values[0] === 'number' ? values[0] : 1280
    const opened = await openPptx(await createBlankPptx())
    const size = asRecord(values[1])
    const validSide = (value: unknown): value is number =>
      typeof value === 'number' && Number.isInteger(value) && value >= 914400 && value <= 51206400
    if (size && validSide(size.cx) && validSide(size.cy)) setSlideSize(opened, size.cx, size.cy)
    const grid = asRecord(values[2])
    if (
      grid &&
      typeof grid.snapToGrid === 'boolean' &&
      typeof grid.gridSpacingEmu === 'number' &&
      Number.isFinite(grid.gridSpacingEmu)
    ) {
      setViewSettings(opened, { snapToGrid: grid.snapToGrid, gridSpacing: grid.gridSpacingEmu })
    }
    state.pendingPath = null
    state.newBlank = false
    state.session = {
      path: '',
      opened,
      fitWidthPx,
      dirty: false,
      undoStack: [],
      redoStack: [],
      transformPreview: false,
    }
    options.onSessionOpened?.(ctx, state.session)
    return openResult(state.session)
  })

  core.register('slides:open', async (params, ctx) => {
    const selectedPath = options.pickOpenPath
      ? await options.pickOpenPath(ctx)
      : (await ctx.dialog?.showOpenDialog({
          title: 'Open presentation',
          filters: [{ name: 'PowerPoint', extensions: [...OPENABLE_DECK_EXTENSIONS, 'potx'] }],
        }))?.filePaths[0] ?? null
    if (!selectedPath) return null
    return openPath(
      selectedPath,
      typeof params === 'number' ? params : 1280,
      rendererState(ctx),
      ctx,
    )
  })

  core.register('slides:get-render-slides', (_params, ctx) => {
    const session =
      typeof ctx.senderId === 'number' && options.presenterId?.(ctx.senderId) !== undefined
        ? linked.showSession(ctx)
        : active(ctx)
    return session ? renderSlides(session) : []
  })
  core.register('slides:is-dirty', (_params, ctx) => {
    const session = active(ctx)
    return session ? sessionDirty(session) : false
  })

  core.register('slides:undo', (_params, ctx) => {
    const session = active(ctx)
    if (session?.masterEdit) return null
    if (!session) return null
    settleStaleHistoryBatch(session, ctx, options)
    if (session?.transformPreview) {
      cancelTransformPreview(session, ctx, -1, options)
      return renderSlides(session)
    }
    if (session.undoStack.length === 0) return null
    session.redoStack.push(takeSnapshot(session))
    restoreSnapshot(session, session.undoStack.pop()!)
    journalReset(session)
    notifyHistory(session, ctx, options.onHistoryChanged)
    options.onSessionChanged?.(ctx, session)
    return renderSlides(session)
  })

  core.register('slides:redo', (_params, ctx) => {
    const session = active(ctx)
    if (!session || session.masterEdit) return null
    settleStaleHistoryBatch(session, ctx, options)
    if (session.transformPreview || session.redoStack.length === 0) return null
    session.undoStack.push(takeSnapshot(session))
    restoreSnapshot(session, session.redoStack.pop()!)
    journalReset(session)
    notifyHistory(session, ctx, options.onHistoryChanged)
    options.onSessionChanged?.(ctx, session)
    return renderSlides(session)
  })

  core.register('slides:history-batch-begin', (_params, ctx) => {
    const session = active(ctx)
    if (!session) return false
    if (session.historyBatch) {
      session.historyBatch.depth += 1
      return true
    }
    session.historyBatch = {
      depth: 1,
      undoStart: session.undoStack.length,
      before: takeSnapshot(session),
    }
    return true
  })

  core.register('slides:history-batch-end', (_params, ctx) => {
    const session = active(ctx)
    const batch = session?.historyBatch
    if (!session || !batch) return null
    batch.depth -= 1
    if (batch.depth > 0) return null
    session.historyBatch = undefined
    if (session.undoStack.length <= batch.undoStart) return null
    session.undoStack.splice(batch.undoStart)
    session.undoStack.push(batch.before)
    notifyHistory(session, ctx, options.onHistoryChanged)
    const id = nextSlidesAiSnapshotId++
    const snapshots = (session.aiSnapshots ??= new Map())
    snapshots.set(id, batch.before)
    while (snapshots.size > MAX_SLIDES_AI_SNAPSHOTS) {
      const first = snapshots.keys().next().value
      if (first === undefined) break
      snapshots.delete(first)
    }
    return id
  })

  core.register('slides:ai-snapshot-restore', (params, ctx) => {
    const session = active(ctx)
    const id = Array.isArray(params) ? params[0] : params
    if (
      !session ||
      session.masterEdit ||
      session.historyBatch ||
      typeof id !== 'number' ||
      !Number.isInteger(id)
    ) {
      return null
    }
    const snapshot = session.aiSnapshots?.get(id)
    if (!snapshot) return null
    pushSessionHistory(session, takeSnapshot(session), ctx, options)
    restoreSnapshot(session, snapshot)
    journalReset(session)
    notifyHistory(session, ctx, options.onHistoryChanged)
    options.onSessionChanged?.(ctx, session)
    return renderSlides(session)
  })
  core.register('slides:consume-headless-export', (_params, ctx) =>
    ctx.headlessExport?.editor === 'slides'
      ? ctx.headlessExport.takeOutputPath()
      : ctx.transport === 'electron' && typeof ctx.senderId === 'number'
        ? (options.consumeHeadlessExport?.(ctx.senderId) ?? null)
        : null,
  )

  core.register('slides:get-layouts', (_params, ctx) => {
    const session = active(ctx)
    if (!session) return null
    const layouts = listSlideLayouts(session.opened.archive)
    if (shouldOfferBuiltinLayouts(layouts)) {
      layouts.push(
        ...builtinLayoutInfos(
          session.opened.deck.size,
          new Set(layouts.map((layout) => layout.name)),
        ),
      )
    }
    return { layouts, size: { ...session.opened.deck.size } }
  })

  core.register('slides:get-transition-info', (params, ctx) => {
    const values = Array.isArray(params) ? params : [params]
    const session = values[1] === true ? linked.showSession(ctx) : active(ctx)
    const index = typeof values[0] === 'number' ? values[0] : -1
    const slide = session?.opened.deck.slides[index]
    return slide
      ? transitionInfo(slide)
      : {
          kind: 'none',
          variant: null,
          durationMs: null,
          advanceOnClick: true,
          advanceMs: null,
        }
  })

  core.register('slides:get-animations', (params, ctx) => {
    const values = Array.isArray(params) ? params : [params]
    const session = values[1] === true ? linked.showSession(ctx) : active(ctx)
    const index = typeof values[0] === 'number' ? values[0] : -1
    const slide = session?.opened.deck.slides[index]
    if (!session || !slide) return []
    const now = new Date()
    return slideAnimationItems(slide, readThemeScheme(session.opened)?.colors, (part) =>
      renderPage(session, index, now, part),
    )
  })

  core.register('slides:get-custom-shows', (_params, ctx) => {
    const session = active(ctx)
    return session ? readCustomShows(session.opened) : []
  })

  core.register('slides:get-shape-keys', (params, ctx) => {
    const values = Array.isArray(params) ? params : [params]
    const session = values[1] === true ? linked.showSession(ctx) : active(ctx)
    const slideIndex = values[0]
    const slide =
      session && typeof slideIndex === 'number' ? session.opened.deck.slides[slideIndex] : undefined
    if (!slide) return []
    return slide.elements.map((element) => ({
      sourceId: element.id,
      spid: elementSpid(element),
      name: element.name ?? '',
    }))
  })

  core.register('slides:get-sections', (_params, ctx) => {
    const session = active(ctx)
    return session ? getSections(session.opened) : []
  })

  core.register('slides:get-notes', (params, ctx) => {
    const session = linked.showSession(ctx)
    const index = typeof params === 'number' ? params : -1
    const slide = session?.opened.deck.slides[index]
    return session && slide ? getSlideNotes(session.opened.archive, slide.path) : ''
  })

  core.register('slides:get-notes-equations', (params, ctx) => {
    const session = linked.showSession(ctx)
    const index = typeof params === 'number' ? params : -1
    const slide = session?.opened.deck.slides[index]
    return session && slide ? getSlideNotesEquations(session.opened.archive, slide.path) : []
  })

  core.register('slides:get-comments', (params, ctx) => {
    const session = active(ctx)
    const index = typeof params === 'number' ? params : -1
    const slide = session?.opened.deck.slides[index]
    return session && slide ? getSlideComments(session.opened.archive, slide.path) : []
  })

  core.register('slides:get-transition', (params, ctx) => {
    const session = active(ctx)
    const index = typeof params === 'number' ? params : -1
    const slide = session?.opened.deck.slides[index]
    return slide ? getSlideTransition(slide) : 'none'
  })

  core.register('slides:get-show-timing', (params, ctx) => {
    const session = linked.showSession(ctx)
    const slideIndex = typeof params === 'number' ? params : -1
    const slide = session?.opened.deck.slides[slideIndex]
    if (!slide) return { advanceMs: null, narrationIds: [] }
    const timing = getSlideTransitionOptions(slide)
    const { advanceOnClick, ...transition } = timing
    const sound = readSlideTransitionSoundXml(slide.bodySuffix)
    const narration = new Set(narrationSpids(slide))
    const targets = animTargets(slide)
    const called = mediaCallSpids(slide).flatMap((spid) => targets.get(spid)?.el.id ?? [])
    return {
      advanceOnClick,
      transition,
      ...(sound.kind === 'file'
        ? { sound: { kind: 'file', name: sound.name, loop: sound.loop } }
        : sound.kind === 'stop'
          ? { sound: { kind: 'stop' } }
          : {}),
      advanceMs: getSlideAdvanceTime(slide),
      ...(called.length ? { mediaCallIds: called } : {}),
      narrationIds: slide.elements
        .filter((element) => narration.has(elementSpid(element) ?? -1))
        .map((element) => element.id),
    }
  })

  core.register('slides:get-properties', async (_params, ctx) => {
    const session = active(ctx)
    if (!session) return null
    let file: Record<string, unknown> | null = null
    if (session.path) {
      const info = await stat(session.path).catch(() => null)
      if (info) {
        file = {
          path: session.path,
          sizeBytes: info.size,
          createdMs: info.birthtimeMs,
          modifiedMs: info.mtimeMs,
        }
      }
    }
    return { ...readDeckProperties(session.opened), file }
  })

  core.register('slides:set-properties', (params, ctx) => {
    const session = active(ctx)
    const changes = asRecord(params)
    if (!session || !changes) return false
    const result = runSessionTxn(session, ctx, { ops: [{ op: 'setProperties', ...changes }] })
    return result.applied
  })

  core.register('slides:get-read-only', (_params, ctx) => {
    const session = active(ctx)
    return {
      recommended: !!session && readReadOnlyRecommended(session.opened),
      readOnly: !!session?.readOnly,
      asked: !!session?.readOnlyAsked || !session?.path,
    }
  })

  core.register('slides:set-read-only-recommended', (params, ctx) => {
    const session = active(ctx)
    if (!session) return false
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'setReadOnlyRecommended', on: params === true }],
    })
    if (!result.applied) return false
    session.readOnlyAsked = true
    return true
  })

  core.register('slides:set-read-only', (params, ctx) => {
    const session = active(ctx)
    if (!session) return
    session.readOnly = params === true
    session.readOnlyAsked = true
    if (!session.readOnly) applySavedView(session)
    for (const other of rendererContexts.values()) {
      if (rendererStateKey(other) !== rendererStateKey(ctx) && active(other) === session) {
        other.emit?.('slides:read-only', session.readOnly)
      }
    }
  })

  core.register('slides:get-page-header-footer', (_params, ctx) => {
    const session = active(ctx)
    return session ? readPageHeaderFooter(session.opened.archive) : null
  })

  core.register('slides:apply-theme', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || !op) return null
    const payload = {
      op: 'applyTheme',
      name: op.name,
      colors: op.colors,
      ...(op.majorFont ? { majorFont: op.majorFont } : {}),
      ...(op.minorFont ? { minorFont: op.minorFont } : {}),
    }
    const plan = runTxn(session.opened, { ops: [payload], dryRun: true })
    if (plan.failures?.length) return { error: plan.failures[0]!.error }
    const result = runSessionTxn(session, ctx, { ops: [payload] })
    if (!result.applied) {
      return { error: result.failures?.[0]?.error ?? 'applyTheme failed' }
    }
    const patched = asRecord(result.records?.[0]?.after)?.patched
    if (patched === 0) {
      session.undoStack.pop()
      session.dirty = false
    }
    session.opened = reparseDeck(session.opened)
    options.onSessionChanged?.(ctx, session)
    return renderSlides(session)
  })

  core.register('slides:set-theme-colors', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || !op) return null
    const payload = { op: 'setThemeColors', name: op.name, colors: op.colors }
    const plan = runTxn(session.opened, { ops: [payload], dryRun: true })
    if (plan.failures?.length) return null
    const result = runSessionTxn(session, ctx, { ops: [payload] })
    if (!result.applied) {
      session.undoStack.pop()
      return null
    }
    session.opened = reparseDeck(session.opened)
    options.onSessionChanged?.(ctx, session)
    return renderSlides(session)
  })

  core.register('slides:get-header-footer', (params, ctx) => {
    const session = active(ctx)
    const slideIndex = typeof params === 'number' ? params : -1
    const slide = session?.opened.deck.slides[slideIndex]
    return slide ? readHeaderFooter(slide) : { footer: null, slideNum: false, date: null }
  })

  core.register('slides:apply-page-header-footer', (params, ctx) => {
    const session = active(ctx)
    const settings = asRecord(params)
    if (!session || !settings) return false
    const result = runSessionTxn(session, ctx, { ops: [{ op: 'applyPageHeaderFooter', settings }] })
    return result.applied
  })

  core.register('slides:apply-header-footer', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      !op ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      (op.footer !== undefined && op.footer !== null && typeof op.footer !== 'string') ||
      (op.date !== undefined && op.date !== null && typeof op.date !== 'string')
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'applyHeaderFooter',
          settings: {
            footer: op.footer ?? null,
            slideNum: op.slideNum === true,
            date: op.date ?? null,
            ...(op.dateAuto === true ? { dateAuto: true } : {}),
          },
        },
      ],
    })
    if (!result.applied) return null
    session.fitWidthPx = op.fitWidthPx
    return renderSlides(session)
  })

  core.register('slides:notes-page-texts', (params, ctx) => {
    const session = active(ctx)
    if (!session || !Array.isArray(params)) return []
    const { archive, deck } = session.opened
    const first = firstSlideNumber(archive)
    const now = new Date()
    const dateText = (type: string, lang: string | undefined) => formatDateField(type, now, lang)
    return params.map((value) => {
      if (typeof value !== 'number' || !Number.isInteger(value)) return []
      const slide = deck.slides[value]
      return slide
        ? notesPageTexts(archive, notesPathForSlide(archive, slide.path), first + value, dateText)
        : []
    })
  })

  core.register('slides:handout-page-texts', (params, ctx) => {
    const session = active(ctx)
    if (!session) return null
    const requested = typeof params === 'number' && Number.isFinite(params) ? params : 0
    const pages = Math.max(0, Math.min(Math.trunc(requested), 5000))
    const now = new Date()
    const dateText = (type: string, lang: string | undefined) => formatDateField(type, now, lang)
    return {
      page: notesPageSize(session.opened.archive),
      pages: Array.from({ length: pages }, (_, index) =>
        handoutPageTexts(session.opened.archive, index + 1, dateText),
      ),
    }
  })

  core.register('slides:handout-setup', (_params, ctx) => {
    const session = active(ctx)
    return session ? readHandoutSetup(session.opened) : null
  })

  core.register('slides:notes-page-frames', (_params, ctx) => {
    const session = active(ctx)
    if (!session) return null
    const own = notesPageFrames(session.opened.archive)
    return {
      frames: own ?? defaultNotesPageFrames(session.opened.archive),
      fromMaster: !!own,
    }
  })

  core.register('slides:master-enter', (params, ctx) => {
    const session = active(ctx)
    if (!session) return null
    const values = Array.isArray(params) ? params : [params]
    const requestedWidth = values[0]
    const fitWidthPx =
      typeof requestedWidth === 'number' && Number.isFinite(requestedWidth) && requestedWidth > 0
        ? requestedWidth
        : session.fitWidthPx
    const view = values[1] === 'notes' || values[1] === 'handout' ? values[1] : 'slide'
    session.masterEdit = null
    if (view !== 'slide') return enterPageMaster(session, view, fitWidthPx)

    session.fitWidthPx = fitWidthPx
    const items: Array<Record<string, unknown>> = []
    for (const part of listMasterParts(session.opened.archive)) {
      const slide = parseMasterPart(session.opened.archive, part.partPath)
      if (!slide) continue
      const rendered = buildRenderSlide(slide, session.opened.deck.size, {
        fitWidthPx,
        media: (mediaRef) => {
          const path = mediaRef.replace(/^\//, '')
          const bytes = session.opened.archive.readBytes(path)
          return bytes
            ? 'data:' + mimeFor(path) + ';base64,' + Buffer.from(bytes).toString('base64')
            : undefined
        },
      })
      items.push({
        partPath: part.partPath,
        kind: part.kind,
        name: part.name,
        slide: rendered,
      })
      if (!session.masterEdit) session.masterEdit = { partPath: part.partPath, slide }
    }
    return items.length ? { view: 'slide', items } : null
  })

  core.register('slides:master-open', (params, ctx) => {
    const session = active(ctx)
    if (!session || typeof params !== 'string') return null
    const current = session.masterEdit
    if (current?.page && current.partPath === params) return renderMasterSlide(session)
    const slide = parseMasterPart(session.opened.archive, params)
    if (!slide) return null
    session.masterEdit = { partPath: params, slide }
    return renderMasterSlide(session)
  })

  core.register('slides:master-close', (_params, ctx) => {
    const session = active(ctx)
    if (!session) return null
    session.masterEdit = null
    return renderSlides(session)
  })

  core.register('slides:master-set-placeholder', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const page = session?.masterEdit?.page
    if (
      !session ||
      !page ||
      typeof input?.placeholder !== 'string' ||
      typeof input.visible !== 'boolean'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setMasterPlaceholder',
          master: page.kind,
          placeholder: input.placeholder,
          visible: input.visible,
        } as Parameters<typeof runTxn>[1]['ops'][number],
      ],
    })
    if (!result.applied) return null
    const slide = parseMasterPart(session.opened.archive, session.masterEdit!.partPath)
    if (!slide) return null
    session.masterEdit!.slide = slide
    page.pending = false
    session.metaDirty = true
    return renderMasterSlide(session)
  })

  core.register('slides:master-set-handout-setup', (params, ctx) => {
    const session = active(ctx)
    const setup = asRecord(params)
    const kind = session?.masterEdit?.page?.kind
    if (
      !session ||
      !setup ||
      (setup.orientation !== 'portrait' && setup.orientation !== 'landscape')
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'setHandoutSetup', orientation: setup.orientation }],
    })
    if (!result.applied) return null
    session.metaDirty = true
    const entered = kind
      ? enterPageMaster(session, kind, session.masterEdit?.page?.fitWidthPx ?? session.fitWidthPx)
      : null
    const first = asRecord(Array.isArray(entered) ? entered[0] : entered)?.items
    const items = Array.isArray(first) ? first : null
    const item = asRecord(items?.[0])
    return asRecord(item?.slide) as RenderSlide | null
  })

  core.register('slides:master-edit-text', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const master = session?.masterEdit
    if (
      !session ||
      !master ||
      typeof input?.sourceId !== 'string' ||
      !Array.isArray(input.paragraphs)
    ) {
      return null
    }
    const result = masterTransaction(session, ctx, {
      op: 'setText',
      target: { part: master.partPath, el: input.sourceId },
      paragraphs: input.paragraphs,
    } as Parameters<typeof runTxn>[1]['ops'][number])
    if (!result?.applied) return null
    session.metaDirty = true
    return renderMasterSlide(session)
  })

  core.register('slides:master-edit-transform', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const master = session?.masterEdit
    const fields = [
      input?.xPx,
      input?.yPx,
      input?.wPx,
      input?.hPx,
      input?.rotationDeg,
      input?.fitWidthPx,
    ]
    if (
      !session ||
      !master ||
      typeof input?.sourceId !== 'string' ||
      !fields.every((value) => typeof value === 'number' && Number.isFinite(value)) ||
      (input.fitWidthPx as number) <= 0
    ) {
      return null
    }
    const element = master.slide.elements.find((candidate) => candidate.id === input.sourceId)
    if (!element) return null
    const baseWidthPx = masterSize(session).cx / EMU_PER_PX_96
    const scale = (input.fitWidthPx as number) / baseWidthPx
    if (!Number.isFinite(scale) || scale <= 0) return null
    const toEmu = (value: number) => Math.round((value / scale) * EMU_PER_PX_96)
    if (input.preview === true) {
      if (!session.transformPreview) {
        session.previewRedo = session.redoStack
        pushSessionHistory(session, takeSnapshot(session), ctx, options)
        session.transformPreview = true
      }
      element.transform = {
        ...element.transform,
        offset: {
          x: toEmu(input.xPx as number),
          y: toEmu(input.yPx as number),
          cx: toEmu(input.wPx as number),
          cy: toEmu(input.hPx as number),
        },
        rot: Math.round((input.rotationDeg as number) * 60000),
      }
      return renderMasterSlide(session)
    }

    const result = masterTransaction(session, ctx, {
      op: 'setTransform',
      target: { part: master.partPath, el: input.sourceId },
      box: {
        x: toEmu(input.xPx as number),
        y: toEmu(input.yPx as number),
        cx: toEmu(input.wPx as number),
        cy: toEmu(input.hPx as number),
      },
      rotDeg: input.rotationDeg,
    } as Parameters<typeof runTxn>[1]['ops'][number])
    if (!result?.applied) return null
    if (session.transformPreview) {
      session.transformPreview = false
      session.previewRedo = undefined
      notifyHistory(session, ctx, options.onHistoryChanged)
      options.onSessionChanged?.(ctx, session)
    }
    session.metaDirty = true
    return renderMasterSlide(session)
  })

  core.register('slides:master-edit-fill', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const master = session?.masterEdit
    if (!session || !master || typeof input?.sourceId !== 'string') return null
    const fill = normalizeFill(input.fill)
    if (fill === null) return null
    const result = masterTransaction(session, ctx, {
      op: 'setFill',
      target: { part: master.partPath, el: input.sourceId },
      fill,
    } as Parameters<typeof runTxn>[1]['ops'][number])
    if (!result?.applied) return null
    session.metaDirty = true
    return renderMasterSlide(session)
  })

  core.register('slides:master-edit-stroke', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const master = session?.masterEdit
    if (!session || !master || typeof input?.sourceId !== 'string') return null
    const stroke = asRecord(input.stroke)
    const result = masterTransaction(session, ctx, {
      op: 'setStroke',
      target: { part: master.partPath, el: input.sourceId },
      stroke:
        input.stroke === null
          ? null
          : stroke && typeof stroke.color === 'string' && typeof stroke.widthPt === 'number'
            ? { color: stroke.color, widthEmu: Math.round(stroke.widthPt * EMU_PER_PT) }
            : undefined,
    } as Parameters<typeof runTxn>[1]['ops'][number])
    if (!result?.applied) return null
    session.metaDirty = true
    return renderMasterSlide(session)
  })

  core.register('slides:master-delete-element', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const master = session?.masterEdit
    if (!session || !master || typeof input?.sourceId !== 'string') return null
    const result = masterTransaction(session, ctx, {
      op: 'deleteElement',
      target: { part: master.partPath, el: input.sourceId },
    } as Parameters<typeof runTxn>[1]['ops'][number])
    if (!result?.applied) return null
    session.metaDirty = true
    return renderMasterSlide(session)
  })

  core.register('slides:master-add-element', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const master = session?.masterEdit
    const fields = [input?.xPx, input?.yPx, input?.wPx, input?.hPx, input?.fitWidthPx]
    if (
      !session ||
      !master ||
      typeof input?.kind !== 'string' ||
      !fields.every((value) => typeof value === 'number' && Number.isFinite(value)) ||
      (input.fitWidthPx as number) <= 0
    ) {
      return null
    }
    const baseWidthPx = masterSize(session).cx / EMU_PER_PX_96
    const scale = (input.fitWidthPx as number) / baseWidthPx
    if (!Number.isFinite(scale) || scale <= 0) return null
    const toEmu = (value: number) => Math.round((value / scale) * EMU_PER_PX_96)
    const stroke = asRecord(input.stroke)
    const result = masterTransaction(session, ctx, {
      op: 'addElement',
      target: { part: master.partPath },
      kind: input.kind,
      offset: {
        x: toEmu(input.xPx as number),
        y: toEmu(input.yPx as number),
        cx: toEmu(input.wPx as number),
        cy: toEmu(input.hPx as number),
      },
      ...(Array.isArray(input.paragraphs) && input.paragraphs.length
        ? { paragraphs: input.paragraphs }
        : {}),
      ...(typeof input.fillColor === 'string' ? { fill: input.fillColor } : {}),
      ...(stroke && typeof stroke.color === 'string' && typeof stroke.widthPt === 'number'
        ? { stroke: { color: stroke.color, widthEmu: Math.round(stroke.widthPt * EMU_PER_PT) } }
        : {}),
      ...(asRecord(input.bodyPr) ? { bodyPr: input.bodyPr } : {}),
    } as Parameters<typeof runTxn>[1]['ops'][number])
    const sourceId = result?.records?.[0]?.created?.[0]
    if (!result?.applied || !sourceId) return null
    session.metaDirty = true
    return { slide: renderMasterSlide(session), sourceId }
  })

  core.register('slides:master-guides', (_params, ctx) => {
    const session = active(ctx)
    const master = session?.masterEdit
    return session && master && !master.page ? partGuides(session, master.partPath) : []
  })

  core.register('slides:master-set-guides', (params, ctx) => {
    const session = active(ctx)
    const master = session?.masterEdit
    if (!session || !master || master.page || session.readOnly || !Array.isArray(params)) {
      return false
    }
    const guides = params.map((guide) => toDeckGuide(guide, session.opened.deck.size))
    if (guides.some((guide) => guide === null)) return false
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setPartGuides',
          part: master.partPath,
          guides: guides as DeckGuide[],
        } as Parameters<typeof runTxn>[1]['ops'][number],
      ],
    })
    if (!result.applied) return false
    session.metaDirty = true
    return true
  })

  core.register('slides:inherited-guides', (params, ctx) => {
    const session = active(ctx)
    if (!session) return { layout: [], master: [] }
    const of = Array.isArray(params) ? params[0] : params
    if (typeof of === 'string') {
      if (!of.includes('/slideLayouts/')) return { layout: [], master: [] }
      const open = session.masterEdit?.partPath === of ? session.masterEdit.slide : null
      const masterPath = (open ?? parseMasterPart(session.opened.archive, of))?.masterPath
      return { layout: [], master: partGuides(session, masterPath) }
    }
    const slide = typeof of === 'number' ? session.opened.deck.slides[of] : undefined
    return {
      layout: partGuides(session, slide?.layoutPath),
      master: partGuides(session, slide?.masterPath),
    }
  })

  core.register('slides:get-link', (params, ctx) => {
    const session = active(ctx)
    const values = Array.isArray(params) ? params : [params]
    const slideIndex = typeof values[0] === 'number' ? values[0] : -1
    const sourceId = values[1]
    return session && typeof sourceId === 'string'
      ? getElementLink(session.opened, slideIndex, sourceId)
      : null
  })

  core.register('slides:get-slide-links', (params, ctx) => {
    const session = active(ctx)
    const slideIndex = typeof params === 'number' ? params : -1
    return session
      ? getSlideLinks(session.opened, slideIndex).map(({ elementId, target }) => ({
          sourceId: elementId,
          target,
        }))
      : []
  })

  core.register('slides:get-run-links', (params, ctx) => {
    const session = active(ctx)
    const slideIndex = typeof params === 'number' ? params : -1
    return session
      ? getRunLinks(session.opened, slideIndex).map(({ elementId, ...rest }) => ({
          sourceId: elementId,
          ...rest,
        }))
      : []
  })

  core.register('slides:get-actions', (params, ctx) => {
    const session = active(ctx)
    const values = Array.isArray(params) ? params : [params]
    const slideIndex = typeof values[0] === 'number' ? values[0] : -1
    const sourceId = values[1]
    const groupId = values[2]
    const slide = session?.opened.deck.slides[slideIndex]
    if (!session || !slide || typeof sourceId !== 'string') return {}
    if (typeof groupId === 'string' && groupId) {
      return getElementActions(session.opened, slideIndex, sourceId, groupId)
    }
    const element = slide.elements.find((candidate) => matchesElementRef(candidate, sourceId))
    return element ? getElementActions(session.opened, slideIndex, element.id) : {}
  })

  core.register('slides:set-actions', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      (op.groupId !== undefined && typeof op.groupId !== 'string')
    ) {
      return null
    }

    for (const actionValue of [op.click, op.hover]) {
      if (actionValue === null || actionValue === undefined) continue
      const action = asRecord(actionValue)
      if (!action) return null
      const link = asRecord(action.link)
      if (!link) continue
      if (
        link.kind === 'url' &&
        (typeof link.url !== 'string' ||
          safeExternalUrl(link.url, { allowedProtocols: ['http:', 'https:', 'mailto:'] }) === null)
      ) {
        return null
      }
      if (
        (link.kind === 'file' || link.kind === 'presentation') &&
        (typeof link.target !== 'string' ||
          actionFilePath(link.target, session.path || null) === null)
      ) {
        return null
      }
    }

    const slide = session.opened.deck.slides[op.slideIndex]
    const groupId = typeof op.groupId === 'string' ? op.groupId : undefined
    const topId = groupId ?? op.sourceId
    const top = slide?.elements.find((element) => matchesElementRef(element, topId))
    if (!slide || !top) return null
    const stableTopId = elementDurableId(top) ?? top.id
    const place = groupId ? memberPlace(top, op.sourceId) : []
    if (!place) return null

    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setAction',
          target: { slide: op.slideIndex, el: op.sourceId },
          ...(groupId ? { group: groupId } : {}),
          ...(op.click !== undefined ? { click: op.click } : {}),
          ...(op.hover !== undefined ? { hover: op.hover } : {}),
        },
      ],
    })
    if (!result.applied) return null

    const rebuiltSlide = renderSlides(session)[op.slideIndex]
    if (!rebuiltSlide) return null
    const topAfter = session.opened.deck.slides[op.slideIndex]?.elements.find((element) =>
      matchesElementRef(element, stableTopId),
    )
    let targetAfter = topAfter as (SlideElement & { children?: SlideElement[] }) | undefined
    for (const childIndex of place) targetAfter = targetAfter?.children?.[childIndex]
    return {
      slide: rebuiltSlide,
      sourceId: targetAfter?.id ?? op.sourceId,
      ...(groupId && topAfter ? { groupId: topAfter.id } : {}),
    }
  })

  core.register('slides:equation-latex', (params, ctx) => {
    const values = Array.isArray(params) ? params : []
    const slideIndex = values[0]
    const sourceId = values[1]
    const paragraphIndex = values[2]
    const runIndex = values[3]
    const where = asRecord(values[4])
    const session = active(ctx)
    const slide = session?.opened.deck.slides[typeof slideIndex === 'number' ? slideIndex : -1]
    if (
      !slide ||
      typeof sourceId !== 'string' ||
      typeof paragraphIndex !== 'number' ||
      !Number.isInteger(paragraphIndex) ||
      typeof runIndex !== 'number' ||
      !Number.isInteger(runIndex)
    ) {
      return null
    }
    type EquationText = { paragraphs?: Array<{ runs?: Array<{ rawXml?: string }> }> }
    let text: EquationText | undefined
    const cell = asRecord(where?.cell)
    if (typeof cell?.row === 'number' && typeof cell.col === 'number') {
      const table = slide.elements.find((element) => matchesElementRef(element, sourceId))
      if (table?.type === 'table') {
        const rows = (table as { rows?: Array<Array<{ text?: EquationText }>> }).rows
        text = rows?.[cell.row]?.[cell.col]?.text
      }
    } else if (typeof where?.groupId === 'string') {
      const member = findGroupChild(slide, where.groupId, sourceId)?.chain.at(-1)
      text = (member as { text?: EquationText } | undefined)?.text
    } else {
      const element = slide.elements.find((candidate) => matchesElementRef(candidate, sourceId))
      text = (element as { text?: EquationText } | undefined)?.text
    }
    const run = text?.paragraphs?.[paragraphIndex]?.runs?.[runIndex]
    return run?.rawXml ? equationLatex(run) : null
  })

  core.register('slides:get-slide-actions', (params, ctx) => {
    const session = linked.showSession(ctx)
    const slideIndex = typeof params === 'number' ? params : -1
    return session ? getSlideActions(session.opened, slideIndex) : []
  })

  core.register('slides:get-effect-sound-url', (params, ctx) => {
    const session = linked.showSession(ctx)
    const values = Array.isArray(params) ? params : [params]
    const slideIndex = typeof values[0] === 'number' ? values[0] : -1
    const relationshipId = values[1]
    if (!session || typeof relationshipId !== 'string') return null
    const sound = readSlideSoundBytes(session.opened, slideIndex, relationshipId)
    if (!sound) return null
    const mime: Record<string, string> = {
      mp4: 'video/mp4',
      m4v: 'video/mp4',
      mov: 'video/mp4',
      webm: 'video/webm',
      avi: 'video/x-msvideo',
      mp3: 'audio/mpeg',
      wav: 'audio/wav',
      m4a: 'audio/mp4',
      aac: 'audio/aac',
      ogg: 'audio/ogg',
    }
    return `data:${mime[sound.ext] ?? 'audio/wav'};base64,${Buffer.from(sound.bytes).toString('base64')}`
  })

  core.register('slides:get-action-sound-url', (params, ctx) => {
    const session = linked.showSession(ctx)
    const values = Array.isArray(params) ? params : [params]
    const slideIndex = typeof values[0] === 'number' ? values[0] : -1
    const relationshipId = values[1]
    if (!session || typeof relationshipId !== 'string') return null
    const bytes = readActionSoundBytes(session.opened, slideIndex, relationshipId)
    return bytes ? `data:audio/wav;base64,${Buffer.from(bytes).toString('base64')}` : null
  })

  core.register('slides:media-data', (params, ctx) => {
    const values = Array.isArray(params) ? params : [params]
    const session = values[2] === true ? linked.showSession(ctx) : active(ctx)
    const slideIndex = typeof values[0] === 'number' ? values[0] : -1
    const sourceId = values[1]
    const slide = session?.opened.deck.slides[slideIndex]
    if (!session || !slide || typeof sourceId !== 'string') return null
    const element = elementAtAnyDepth(slide.elements, sourceId)
    const media = element?.type === 'picture' ? asRecord(asRecord(element)?.media) : undefined
    if (!media || typeof media.target !== 'string') return null
    if (media.external === true) return { kind: media.kind, dataUrl: media.target }
    const bytes = session.opened.archive.readBytes(media.target)
    if (!bytes) return null
    const ext = media.target.split('.').pop()?.toLowerCase() ?? ''
    const mime: Record<string, string> = {
      mp4: 'video/mp4',
      m4v: 'video/mp4',
      mov: 'video/mp4',
      webm: 'video/webm',
      avi: 'video/x-msvideo',
      mp3: 'audio/mpeg',
      wav: 'audio/wav',
      m4a: 'audio/mp4',
      aac: 'audio/aac',
      ogg: 'audio/ogg',
    }
    const fallback = media.kind === 'video' ? 'video/mp4' : 'audio/mpeg'
    return {
      kind: media.kind,
      dataUrl: `data:${mime[ext] ?? fallback};base64,${Buffer.from(bytes).toString('base64')}`,
    }
  })

  core.register('slides:model3d-data', (params, ctx) => {
    const session = active(ctx)
    const values = Array.isArray(params) ? params : [params]
    const slideIndex = typeof values[0] === 'number' ? values[0] : -1
    const sourceId = values[1]
    const slide = session?.opened.deck.slides[slideIndex]
    if (!session || !slide || typeof sourceId !== 'string') return null
    const element = elementAtAnyDepth(slide.elements, sourceId)
    const model3d = element?.type === 'picture' ? asRecord(asRecord(element)?.model3d) : undefined
    const target = typeof model3d?.target === 'string' ? model3d.target : null
    const bytes = target ? session.opened.archive.readBytes(target) : undefined
    return bytes ? new Uint8Array(bytes) : null
  })

  core.register('slides:picture-effect-source', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (!session || typeof input?.slideIndex !== 'number' || typeof input.sourceId !== 'string') {
      return null
    }
    const slide = session.opened.deck.slides[input.slideIndex]
    const element = slide ? elementAtAnyDepth(slide.elements, input.sourceId) : undefined
    if (element?.type !== 'picture') return null
    const base = pictureEffectBase(element)
    const bytes = session.opened.archive.readBytes(base.path)
    const ext = extname(base.path).slice(1).toLowerCase()
    if (!bytes || !isSupportedImageExt(ext)) return null
    return {
      base64: Buffer.from(bytes).toString('base64'),
      ext,
      effects: base.burnIn ? null : ((element as { imgEffects?: unknown }).imgEffects ?? null),
    }
  })

  core.register('slides:compress-pictures', async (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      !input ||
      typeof input.slideIndex !== 'number' ||
      !Number.isInteger(input.slideIndex) ||
      (input.ppi !== null &&
        (typeof input.ppi !== 'number' || !Number.isFinite(input.ppi) || input.ppi <= 0)) ||
      typeof input.deleteCropped !== 'boolean' ||
      (input.sourceIds !== undefined &&
        (!Array.isArray(input.sourceIds) ||
          input.sourceIds.some((id) => typeof id !== 'string'))) ||
      session.readOnly ||
      options.canEdit?.(ctx) === false
    ) {
      return null
    }

    const codec = await options.imageCodec?.()
    if (!codec) return null
    try {
      const master = session.masterEdit
      const beforeCompression = takeSnapshot(session)
      const masterBeforeCompression = structuredClone(master)
      const partsFor = (partPath: string, page: boolean) => {
        const slide =
          master?.partPath === partPath
            ? master.slide
            : parseMasterPart(session.opened.archive, partPath)
        if (!slide) return []
        const { elements, bodyPrefix, background } = slide
        return [
          {
            part: partPath,
            slide,
            elements,
            ...(page ? { bodyPrefix, background } : {}),
          },
        ]
      }
      const handout = pageMasterPath(session.opened.archive, 'handout')
      const parts = input.sourceIds
        ? master
          ? partsFor(master.partPath, !master.page)
          : []
        : [
            ...listMasterParts(session.opened.archive).flatMap((part) =>
              partsFor(part.partPath, true),
            ),
            ...(handout ? partsFor(handout, false) : []),
          ]
      const { ops, before, after } = await compressOps(
        [...session.opened.deck.slides, ...parts],
        (path) => session.opened.archive.readBytes(path),
        {
          slideIndex: master ? session.opened.deck.slides.length : input.slideIndex,
          ...(Array.isArray(input.sourceIds) ? { sourceIds: input.sourceIds as string[] } : {}),
          ppi: input.ppi as number | null,
          deleteCropped: input.deleteCropped,
          ...(input.original === true ? { original: true } : {}),
          pageSize: session.opened.deck.size,
        },
        codec,
      )
      if (!ops.length) return { changed: 0, savedBytes: 0, slides: null }
      if (
        ctx.signal?.aborted ||
        active(ctx) !== session ||
        !isDeepStrictEqual(takeSnapshot(session), beforeCompression) ||
        !isDeepStrictEqual(session.masterEdit, masterBeforeCompression)
      ) {
        throw new Error('The presentation changed during compression. Run compression again.')
      }
      const touched = new Map(
        parts
          .filter((part) => ops.some((op) => 'part' in op.target && op.target.part === part.part))
          .map((part) => [part.part, part.slide] as const),
      )
      const result = runSessionTxn(session, ctx, {
        ops,
        ...(touched.size ? { parts: touched } : {}),
      })
      if (!result.applied) return null
      if (touched.size) session.metaDirty = true
      const renderedMaster = master?.page
        ? [
            {
              partPath: master.partPath,
              slide: buildRenderSlide(master.slide, master.page.size, {
                fitWidthPx: master.page.fitWidthPx,
                media: (mediaRef) => {
                  const path = mediaRef.replace(/^\//, '')
                  const bytes = session.opened.archive.readBytes(path)
                  return bytes
                    ? 'data:' + mimeFor(path) + ';base64,' + Buffer.from(bytes).toString('base64')
                    : undefined
                },
                metrics: options.fontMetrics?.(),
                now: new Date(),
              }),
            },
          ]
        : master
          ? listMasterParts(session.opened.archive).flatMap((part) => {
              const slide =
                part.partPath === master.partPath
                  ? master.slide
                  : parseMasterPart(session.opened.archive, part.partPath)
              if (!slide) return []
              return [
                {
                  partPath: part.partPath,
                  slide: buildRenderSlide(slide, session.opened.deck.size, {
                    fitWidthPx: session.fitWidthPx,
                    media: (mediaRef) => {
                      const path = mediaRef.replace(/^\//, '')
                      const bytes = session.opened.archive.readBytes(path)
                      return bytes
                        ? 'data:' +
                            mimeFor(path) +
                            ';base64,' +
                            Buffer.from(bytes).toString('base64')
                        : undefined
                    },
                    metrics: options.fontMetrics?.(),
                    now: new Date(),
                  }),
                },
              ]
            })
          : undefined
      return {
        changed: ops.length,
        savedBytes: Math.max(0, before - after),
        slides: renderSlides(session),
        ...(touched.size ? { reparsed: true } : {}),
        ...(renderedMaster ? { master: renderedMaster } : {}),
      }
    } finally {
      await codec.dispose?.()
    }
  })

  core.register('slides:set-model3d-view', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const rotation = asRecord(input?.rot)
    if (
      !session ||
      typeof input?.slideIndex !== 'number' ||
      !Number.isInteger(input.slideIndex) ||
      typeof input.sourceId !== 'string' ||
      !rotation ||
      !['ax', 'ay', 'az'].every(
        (key) => typeof rotation[key] === 'number' && Number.isFinite(rotation[key]),
      )
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setModel3dView',
          target: { slide: input.slideIndex, el: input.sourceId },
          ax: rotation.ax,
          ay: rotation.ay,
          az: rotation.az,
          ...(typeof input.posterBase64 === 'string'
            ? { poster: input.posterBase64, posterExt: 'png' }
            : {}),
        } as Parameters<typeof runTxn>[1]['ops'][number],
      ],
    })
    return result.applied ? (renderSlides(session)[input.slideIndex] ?? null) : null
  })

  core.register('slides:get-show-setup', (_params, ctx) => {
    const session = active(ctx)
    return session ? readShowSetup(session.opened) : null
  })

  core.register('slides:get-view-settings', (_params, ctx) => {
    const session = active(ctx)
    if (!session) return null
    const { cx, cy } = session.opened.deck.size
    const view = readViewSettings(session.opened)
    return {
      showGuides: view.showGuides,
      snapToGrid: view.snapToGrid,
      gridSpacing: view.gridSpacing / cx,
      gridSpacingEmu: view.gridSpacing,
      guides: view.guides?.map((guide) => toViewGuide(guide, { cx, cy })) ?? null,
    }
  })

  core.register('slides:set-view-settings', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (!session || !input) return false
    const { cx, cy } = session.opened.deck.size
    const guides = Array.isArray(input.guides)
      ? input.guides.map((guide) => toDeckGuide(guide, { cx, cy }))
      : undefined
    if (guides?.some((guide) => guide === null)) return false
    session.view = {
      ...session.view,
      ...(typeof input.snapToGrid === 'boolean' ? { snapToGrid: input.snapToGrid } : {}),
      ...(typeof input.gridSpacingEmu === 'number' ? { gridSpacing: input.gridSpacingEmu } : {}),
      ...(guides ? { guides: guides as DeckGuide[] } : {}),
    }
    return options.canEdit?.(ctx) !== false && applySavedView(session)
  })

  core.register('slides:set-show-setup', (params, ctx) => {
    const session = active(ctx)
    const setup = asRecord(params)
    if (!session || !setup) return false
    const result = runSessionTxn(session, ctx, { ops: [{ op: 'setShowSetup', setup }] })
    if (result.applied) session.dirty = true
    return result.applied
  })

  core.register('slides:get-slide-size', (_params, ctx) => {
    const session = active(ctx)
    return session ? { ...session.opened.deck.size } : null
  })

  core.register('slides:set-slide-size', (params, ctx) => {
    const session = active(ctx)
    const size = asRecord(params)
    if (!session || typeof size?.cx !== 'number' || typeof size.cy !== 'number') return false
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'setSlideSize', cx: size.cx, cy: size.cy }],
    })
    if (result.applied) session.dirty = true
    return result.applied ? renderSlides(session) : null
  })

  core.register('slides:get-theme-colors', (_params, ctx) => {
    const session = active(ctx)
    return session ? readThemeScheme(session.opened) : null
  })

  core.register('slides:get-theme-palette', (params, ctx) => {
    const session = active(ctx)
    const index = typeof params === 'number' ? params : -1
    const slide = session?.opened.deck.slides[index]
    if (!session || !slide) return null
    try {
      return themePalette(session.opened.archive, slide)
    } catch {
      return null
    }
  })

  core.register('slides:set-notes', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.text !== 'string') return false
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'setNotes', target: { slide: op.slideIndex }, text: op.text }],
    })
    if (result.applied) session.dirty = true
    return result.applied
  })

  core.register('slides:set-transition', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.kind !== 'string') return false
    const indexes =
      op.slideIndex === -1
        ? session.opened.deck.slides.map((_slide, index) => index)
        : session.opened.deck.slides[op.slideIndex]
          ? [op.slideIndex]
          : []
    if (indexes.length === 0) return false
    const result = runSessionTxn(session, ctx, {
      ops: indexes.map((slide) => ({
        op: 'setTransition' as const,
        target: { slide },
        kind: op.kind,
        ...(typeof op.variant === 'string' ? { variant: op.variant } : {}),
      })),
    })
    if (result.applied) session.dirty = true
    return result.applied
  })

  core.register('slides:set-transition-sound', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !session.opened.deck.slides[op.slideIndex] ||
      (op.sound === undefined && typeof op.loop !== 'boolean')
    ) {
      return false
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setTransitionSound',
          target: { slide: op.slideIndex },
          ...(op.sound !== undefined ? { sound: op.sound } : { loop: op.loop }),
        },
      ],
    })
    return result.applied
  })

  core.register('slides:get-transition-sound-url', (params, ctx) => {
    const session = linked.showSession(ctx)
    const slideIndex = typeof params === 'number' ? params : -1
    const bytes = session && readSlideTransitionSoundBytes(session.opened, slideIndex)
    return bytes ? `data:audio/wav;base64,${Buffer.from(bytes).toString('base64')}` : null
  })

  core.register('slides:set-transition-options', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      options.canEdit?.(ctx) === false ||
      typeof op?.slideIndex !== 'number' ||
      !session.opened.deck.slides[op.slideIndex]
    ) {
      return false
    }
    const target = { slide: op.slideIndex }
    const ops = [
      ...(op.variant !== undefined || op.durationMs !== undefined || op.advanceOnClick !== undefined
        ? [
            {
              op: 'setTransitionOptions' as const,
              target,
              variant: op.variant,
              durationMs: op.durationMs,
              advanceOnClick: op.advanceOnClick,
            },
          ]
        : []),
      ...(op.advanceMs !== undefined
        ? [{ op: 'setAdvanceTime' as const, target, ms: op.advanceMs }]
        : []),
    ]
    if (!ops.length) return false
    const result = runSessionTxn(session, ctx, { ops })
    if (result.applied) session.dirty = true
    return result.applied
  })

  core.register('slides:set-animations', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || !Array.isArray(op.items)) return false
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'setAnimations', target: { slide: op.slideIndex }, items: op.items }],
    })
    if (result.applied) session.dirty = true
    return result.applied
  })

  core.register('slides:set-sections', (params, ctx) => {
    const session = active(ctx)
    if (!session || !Array.isArray(params)) return null
    const result = runSessionTxn(session, ctx, { ops: [{ op: 'setSections', sections: params }] })
    if (!result.applied) return null
    session.dirty = true
    return getSections(session.opened)
  })

  core.register('slides:remove-section-slides', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (!session || (input?.id !== null && typeof input?.id !== 'string')) return null
    const total = session.opened.deck.slides.length
    const { lead, sections } = normalizeSections(getSections(session.opened), total)
    const id = input?.id as string | null | undefined
    const indexes = id == null ? lead : sections.find((section) => section.id === id)?.slideIndices
    if (!indexes || indexes.length >= total) return null
    const operations: Parameters<typeof runTxn>[1]['ops'] = [...indexes]
      .sort((left, right) => right - left)
      .map((slide) => ({ op: 'deleteSlide', target: { slide } }))
    if (id != null) operations.push({ op: 'removeSection', id })
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, { ops: operations })
    if (!result.applied) return null
    session.metaDirty = true
    return { ...slideUpdate(session, before), sections: getSections(session.opened) }
  })

  core.register('slides:set-text-body-props', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      typeof input?.slideIndex !== 'number' ||
      !Number.isInteger(input.slideIndex) ||
      !asRecord(input.props)
    ) {
      return null
    }
    const targets = Array.isArray(input.targets)
      ? input.targets.map(asRecord).filter((target) => typeof target?.sourceId === 'string')
      : typeof input.sourceId === 'string'
        ? [{ sourceId: input.sourceId, groupId: input.groupId }]
        : []
    if (targets.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ops: targets.map(
        (target) =>
          ({
            op: 'setTextBodyProps',
            target: { slide: input.slideIndex as number, el: target!.sourceId },
            props: input.props,
            ...(typeof target!.groupId === 'string' ? { group: target!.groupId } : {}),
          }) as Parameters<typeof runTxn>[1]['ops'][number],
      ),
    })
    if (!result.applied) return null
    let rendered = renderSlides(session)[input.slideIndex] as RenderSlide | undefined
    for (const target of targets) {
      if (typeof target?.groupId === 'string') continue
      rendered =
        applyTextAutofit(session, input.slideIndex, target!.sourceId as string, rendered) ??
        rendered
    }
    return rendered ?? null
  })

  core.register('slides:add-section', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.atSlideIndex !== 'number' || typeof op.name !== 'string') return null
    return applySectionOp(session, ctx, {
      op: 'addSection',
      atSlideIndex: op.atSlideIndex,
      name: op.name,
    })
  })

  core.register('slides:rename-section', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.id !== 'string' || typeof op.name !== 'string') return null
    return applySectionOp(session, ctx, { op: 'renameSection', id: op.id, name: op.name })
  })

  core.register('slides:remove-section', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.id !== 'string') return null
    return applySectionOp(session, ctx, { op: 'removeSection', id: op.id })
  })

  core.register('slides:move-section', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.id !== 'string' || typeof op.dir !== 'string') return null
    const result = applySectionOp(session, ctx, { op: 'moveSection', id: op.id, dir: op.dir })
    return result === null ? null : { sections: getSections(session.opened) }
  })

  core.register('slides:add-comment', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const slide =
      session?.opened.deck.slides[typeof op?.slideIndex === 'number' ? op.slideIndex : -1]
    if (!session || !slide || typeof op?.slideIndex !== 'number' || typeof op.text !== 'string')
      return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'addComment',
          target: { slide: op.slideIndex },
          author: options.authorName?.() ?? 'GenOffice',
          text: op.text,
        },
      ],
    })
    if (!result.applied) return null
    session.dirty = true
    return getSlideComments(session.opened.archive, slide.path)
  })

  core.register('slides:delete-comment', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const slide =
      session?.opened.deck.slides[typeof op?.slideIndex === 'number' ? op.slideIndex : -1]
    if (
      !session ||
      !slide ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.authorId !== 'string' ||
      typeof op.idx !== 'number'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'deleteComment',
          target: { slide: op.slideIndex },
          authorId: op.authorId,
          idx: op.idx,
        },
      ],
    })
    if (!result.applied) return null
    session.dirty = true
    return getSlideComments(session.opened.archive, slide.path)
  })

  core.register('slides:set-custom-shows', (params, ctx) => {
    const session = active(ctx)
    if (!session || !Array.isArray(params)) return false
    const result = runSessionTxn(session, ctx, { ops: [{ op: 'setCustomShows', shows: params }] })
    if (result.applied) session.dirty = true
    return result.applied
  })

  core.register('slides:delete-element', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.sourceId !== 'string')
      return null
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'deleteElement', target: { slide: op.slideIndex, el: op.sourceId } }],
    })
    if (!result.applied) return null
    session.dirty = true
    return renderSlides(session)[op.slideIndex] ?? null
  })

  core.register('slides:delete-elements', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || !Array.isArray(op.sourceIds)) return null
    const sourceIds = op.sourceIds.filter((id): id is string => typeof id === 'string')
    if (sourceIds.length === 0) return null
    const slideIndex = op.slideIndex
    const ops =
      typeof op.groupId === 'string'
        ? [
            {
              op: 'deleteElement' as const,
              target: { slide: slideIndex },
              group: op.groupId,
              els: sourceIds,
            },
          ]
        : sourceIds.map((id) => ({
            op: 'deleteElement' as const,
            target: { slide: slideIndex, el: id },
          }))
    const result = runSessionTxn(session, ctx, { ops, isolation: 'per_op' })
    if (!result.applied) return null
    session.dirty = true
    return renderSlides(session)[op.slideIndex] ?? null
  })

  core.register('slides:set-hidden', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.hidden !== 'boolean')
      return null
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'setHidden', target: { slide: op.slideIndex }, hidden: op.hidden }],
    })
    if (!result.applied) return null
    session.dirty = true
    return renderSlides(session)[op.slideIndex] ?? null
  })

  core.register('slides:set-slides-hidden', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || !Array.isArray(op?.slideIndexes) || typeof op.hidden !== 'boolean') return null
    const indexes = [
      ...new Set(op.slideIndexes.filter((index): index is number => typeof index === 'number')),
    ]
    if (indexes.length === 0) return null
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: indexes.map((slide) => ({
        op: 'setHidden' as const,
        target: { slide },
        hidden: op.hidden,
      })),
    })
    if (result.applied) session.dirty = true
    return result.applied ? slideUpdate(session, before, indexes) : null
  })

  core.register('slides:insert-equation', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const numeric = [op?.fitWidthPx, op?.xPx, op?.yPx, op?.wPx, op?.hPx]
    if (
      !session ||
      !op ||
      !numeric.every((value) => typeof value === 'number' && Number.isFinite(value)) ||
      (op.fitWidthPx as number) <= 0 ||
      (op.wPx as number) <= 0 ||
      (op.hPx as number) <= 0 ||
      typeof op.slideIndex !== 'number' ||
      typeof op.latex !== 'string' ||
      !session.opened.deck.slides[op.slideIndex]
    ) {
      return null
    }
    const scale = (op.fitWidthPx as number) / (session.opened.deck.size.cx / EMU_PER_PX_96)
    const toEmu = (pixels: number) => Math.round((pixels / scale) * EMU_PER_PX_96)
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'insertEquation',
          target: { slide: op.slideIndex },
          latex: op.latex,
          box: {
            x: toEmu(op.xPx as number),
            y: toEmu(op.yPx as number),
            cx: toEmu(op.wPx as number),
            cy: toEmu(op.hPx as number),
          },
        },
      ],
    })
    const sourceId = result.records?.[0]?.created?.[0]
    if (!result.applied || !sourceId) return null
    session.fitWidthPx = op.fitWidthPx as number
    const slideIndex = op.slideIndex as number
    let rendered = applyTextAutofit(
      session,
      slideIndex,
      sourceId,
      renderSlides(session)[slideIndex] as RenderSlide | undefined,
    )
    const element = session.opened.deck.slides[slideIndex]?.elements.find(
      (candidate) => candidate.id === sourceId,
    )
    if (element) {
      const offset = element.transform.offset
      const x = Math.round(toEmu((op.xPx as number) + (op.wPx as number) / 2) - offset.cx / 2)
      const y = Math.round(toEmu((op.yPx as number) + (op.hPx as number) / 2) - offset.cy / 2)
      element.transform = { ...element.transform, offset: { ...offset, x, y } }
      element.dirtyTransform = true
      rendered = (renderSlides(session)[slideIndex] as RenderSlide | undefined) ?? null
      options.onSessionChanged?.(ctx, session)
    }
    return rendered ? { slide: rendered, sourceId } : null
  })

  core.register('slides:add-element', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      options.canEdit?.(ctx) === false ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.fitWidthPx !== 'number' ||
      typeof op.xPx !== 'number' ||
      typeof op.yPx !== 'number' ||
      typeof op.wPx !== 'number' ||
      typeof op.hPx !== 'number' ||
      typeof op.kind !== 'string'
    ) {
      return null
    }
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const toEmu = (value: number) => Math.round((value / scale) * EMU_PER_PX_96)
    const paragraphs =
      Array.isArray(op.paragraphs) && op.paragraphs.length > 0
        ? op.paragraphs
        : typeof op.text === 'string' && op.text
          ? op.text.split('\n').map((text) => ({ runs: [{ text }] }))
          : undefined
    const stroke = asRecord(op.stroke)
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'addElement',
          target: { slide: op.slideIndex },
          kind: op.kind,
          offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
          ...(paragraphs ? { paragraphs } : {}),
          ...(typeof op.fillColor === 'string' ? { fill: op.fillColor } : {}),
          ...(stroke
            ? {
                stroke: {
                  color: stroke.color,
                  widthEmu:
                    typeof stroke.widthPt === 'number'
                      ? Math.round(stroke.widthPt * EMU_PER_PT)
                      : 12700,
                },
              }
            : {}),
          ...(asRecord(op.bodyPr) ? { bodyPr: op.bodyPr } : {}),
        } as Parameters<typeof runTxn>[1]['ops'][number],
      ],
    })
    if (!result.applied) return null
    session.dirty = true
    session.fitWidthPx = op.fitWidthPx
    const sourceId = result.records?.[0]?.created?.[0]
    const slide = renderSlides(session)[op.slideIndex]
    return slide && sourceId ? { slide, sourceId } : null
  })

  core.register('slides:add-blank-slide', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.sourceIndex !== 'number' || typeof op.fitWidthPx !== 'number')
      return null
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: [
        { op: 'addBlankSlide', target: { slide: op.sourceIndex } },
        ...(op.before
          ? [
              {
                op: 'moveSlide' as const,
                target: { slide: op.sourceIndex },
                to: op.sourceIndex + 1,
              },
            ]
          : []),
      ],
    })
    if (!result.applied) return null
    session.dirty = true
    session.fitWidthPx = op.fitWidthPx
    return {
      ...slideUpdate(session, before),
      index: op.before ? op.sourceIndex : op.sourceIndex + 1,
    }
  })

  core.register('slides:add-slide', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.sourceIndex !== 'number' || typeof op.fitWidthPx !== 'number')
      return null
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'duplicateSlide',
          target: { slide: op.sourceIndex },
          ...(op.clearText ? { clearText: true } : {}),
        },
      ],
    })
    if (!result.applied) return null
    session.dirty = true
    session.fitWidthPx = op.fitWidthPx
    return {
      ...slideUpdate(session, before),
      index: op.sourceIndex + 1,
    }
  })

  core.register('slides:add-slide-with-layout', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.sourceIndex !== 'number' ||
      typeof op.fitWidthPx !== 'number' ||
      typeof op.layoutPath !== 'string'
    ) {
      return null
    }
    const layoutPath = op.layoutPath.startsWith(BUILTIN_LAYOUT_PREFIX)
      ? (ensureBuiltinLayout(
          session.opened.archive,
          session.opened.deck.size,
          op.layoutPath.slice(BUILTIN_LAYOUT_PREFIX.length),
        ) ?? undefined)
      : op.layoutPath
    if (!layoutPath) return null
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'addSlideWithLayout', target: { slide: op.sourceIndex }, layoutPath }],
    })
    if (!result.applied) return null
    session.dirty = true
    session.fitWidthPx = op.fitWidthPx
    return {
      ...slideUpdate(session, before),
      index: op.sourceIndex + 1,
    }
  })

  core.register('slides:delete-slide', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    const slideIndex =
      typeof params === 'number'
        ? params
        : typeof input?.slideIndex === 'number'
          ? input.slideIndex
          : -1
    if (!session || !Number.isInteger(slideIndex)) return null
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'deleteSlide', target: { slide: slideIndex } }],
    })
    return result.applied ? slideUpdate(session, before) : null
  })

  core.register('slides:delete-slides', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      !Array.isArray(op?.slideIndexes) ||
      !op.slideIndexes.every((index) => typeof index === 'number' && Number.isInteger(index))
    ) {
      return null
    }
    const indexes = [...new Set(op.slideIndexes as number[])].sort((a, b) => b - a)
    if (indexes.length === 0 || indexes.length >= session.opened.deck.slides.length) return null
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: indexes.map((index) => ({ op: 'deleteSlide' as const, target: { slide: index } })),
    })
    return result.applied ? slideUpdate(session, before) : null
  })

  core.register('slides:duplicate-slides', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      !Array.isArray(op?.slideIndexes) ||
      !op.slideIndexes.every((index) => typeof index === 'number' && Number.isInteger(index)) ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0
    ) {
      return null
    }
    const indexes = [...new Set(op.slideIndexes as number[])].sort((a, b) => a - b)
    const steps = planSlideDuplicates(indexes)
    if (!steps.length) return null
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: steps.map((step) =>
        'duplicate' in step
          ? { op: 'duplicateSlide' as const, target: { slide: step.duplicate } }
          : { op: 'moveSlide' as const, target: { slide: step.from }, to: step.to },
      ),
    })
    if (!result.applied) return null
    session.fitWidthPx = op.fitWidthPx
    return { ...slideUpdate(session, before), index: Math.max(...indexes) + 1 }
  })

  core.register('slides:move-slides', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      !Array.isArray(op?.slideIndexes) ||
      !op.slideIndexes.every((index) => typeof index === 'number' && Number.isInteger(index)) ||
      typeof op.insertAt !== 'number' ||
      !Number.isInteger(op.insertAt)
    ) {
      return null
    }
    const steps = planSlideMoves(
      session.opened.deck.slides.length,
      op.slideIndexes as number[],
      op.insertAt,
    )
    if (!steps.length) return null
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: steps.map((step) => ({
        op: 'moveSlide' as const,
        target: { slide: step.from },
        to: step.to,
      })),
    })
    return result.applied
      ? { ...slideUpdate(session, before), sections: getSections(session.opened) }
      : null
  })

  core.register('slides:move-slide', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.fromIndex !== 'number' ||
      !Number.isInteger(op.fromIndex) ||
      typeof op.toIndex !== 'number' ||
      !Number.isInteger(op.toIndex)
    ) {
      return null
    }
    const before = slideOrder(session)
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'moveSlide', target: { slide: op.fromIndex }, to: op.toIndex }],
    })
    return result.applied
      ? { ...slideUpdate(session, before), sections: getSections(session.opened) }
      : null
  })

  core.register('slides:set-slide-layout', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || !Number.isInteger(op.slideIndex))
      return null
    const layoutPath =
      typeof op.layoutPath === 'string' && op.layoutPath.startsWith(BUILTIN_LAYOUT_PREFIX)
        ? (ensureBuiltinLayout(
            session.opened.archive,
            session.opened.deck.size,
            op.layoutPath.slice(BUILTIN_LAYOUT_PREFIX.length),
          ) ?? undefined)
        : typeof op.layoutPath === 'string'
          ? op.layoutPath
          : undefined
    if (typeof op.layoutPath === 'string' && !layoutPath) return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setSlideLayout',
          target: { slide: op.slideIndex },
          ...(layoutPath ? { layoutPath } : {}),
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:find-replace', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.find !== 'string' || typeof op.replace !== 'string') return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'findReplace',
          find: op.find,
          replace: op.replace,
          ...(typeof op.matchCase === 'boolean' ? { matchCase: op.matchCase } : {}),
          ...(typeof op.firstOnly === 'boolean' ? { firstOnly: op.firstOnly } : {}),
          ...(typeof op.slideIndex === 'number' ? { slideIndex: op.slideIndex } : {}),
          ...(typeof op.elementId === 'string' ? { elementId: op.elementId } : {}),
        },
      ],
    })
    if (!result.applied) return { count: 0, update: null }
    const after = asRecord(result.records?.[0]?.after)
    const count = typeof after?.count === 'number' ? after.count : 0
    const changed = Array.isArray(after?.changedSlides) ? after.changedSlides : []
    return { count, update: slideUpdate(session, slideOrder(session), changed) }
  })

  core.register('slides:chart-color-schemes', (_params, ctx) => {
    const session = active(ctx)
    return session ? chartColorSchemes(session) : null
  })

  core.register('slides:get-chart-data', (params, ctx) => {
    const session = active(ctx)
    const values = Array.isArray(params) ? params : [params]
    const slideIndex = values[0]
    const sourceId = values[1]
    const groupId = values[2]
    if (
      !session ||
      typeof slideIndex !== 'number' ||
      typeof sourceId !== 'string' ||
      (groupId !== undefined && typeof groupId !== 'string')
    ) {
      return null
    }
    const slide = session.opened.deck.slides[slideIndex]
    return slide
      ? getChartElementData(
          slide,
          sourceId,
          session.opened,
          typeof groupId === 'string' ? groupId : undefined,
        )
      : null
  })

  core.register('slides:list-replaceable-fonts', (_params, ctx) => {
    const session = active(ctx)
    return session
      ? listReplaceableFonts(
          session.opened,
          session.opened.deck.slides.map((slide) => patchSlideXml(slide)),
        )
      : []
  })

  core.register('slides:replace-font', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      typeof input?.from !== 'string' ||
      typeof input.to !== 'string' ||
      typeof input.fitWidthPx !== 'number' ||
      !Number.isFinite(input.fitWidthPx) ||
      input.fitWidthPx <= 0
    ) {
      return null
    }
    const operation = { op: 'replaceFont', from: input.from, to: input.to }
    const plan = runTxn(session.opened, { ops: [operation], dryRun: true })
    if (plan.failures?.length) return { error: plan.failures[0]!.error }
    const result = runSessionTxn(session, ctx, { ops: [operation] })
    if (!result.applied) return { error: result.failures?.[0]?.error ?? 'replaceFont failed' }
    session.opened = reparseDeck(session.opened)
    session.metaDirty = true
    session.fitWidthPx = input.fitWidthPx
    options.onSessionChanged?.(ctx, session)
    return renderSlides(session)
  })

  core.register('slides:edit-chart', async (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      typeof input?.slideIndex !== 'number' ||
      !Number.isInteger(input.slideIndex) ||
      typeof input.sourceId !== 'string'
    ) {
      return null
    }
    const slide = session.opened.deck.slides[input.slideIndex]
    if (!slide) return null
    const topIndex = slide.elements.findIndex((element) =>
      matchesElementRef(
        element,
        typeof input.groupId === 'string' ? input.groupId : (input.sourceId as string),
      ),
    )
    const top = slide.elements[topIndex]
    const path = typeof input.groupId === 'string' && top ? memberPlace(top, input.sourceId) : []
    if (!top || !path) return null
    const elementAtPath = (element: SlideElement | undefined): SlideElement | undefined =>
      path.reduce(
        (current, index) =>
          (current as { children?: SlideElement[] } | undefined)?.children?.[index],
        element,
      )
    const chart = elementAtPath(top)
    if (chart?.type === 'chart' && chart.descr !== 'aislides-chart') {
      const confirmation = await ctx.dialog?.showMessageBox({
        type: 'warning',
        buttons: ['Edit chart', 'Cancel'],
        defaultId: 0,
        cancelId: 1,
        message: 'Editing will simplify this chart',
        detail:
          'This chart comes from an external file. Editing rebuilds it with the application model. Fine-grained formatting such as number formats, trendlines, error bars and per-point styles may be lost.',
      })
      if (!confirmation || confirmation.response !== 0) return null
    }

    const patch: Record<string, unknown> = {}
    const copiedFields = [
      'categories',
      'series',
      'title',
      'legendPos',
      'dataLabels',
      'gridlines',
      'minorGridlines',
      'catGridlines',
      'catMinorGridlines',
      'holeSizePct',
      'dataLabelSpec',
      'valAxisTickOut',
      'catAxisTickOut',
      'catAxisHidden',
      'catAxisLineHidden',
      'dropLines',
      'hiLowLines',
      'dataTable',
      'catAxisTitle',
      'valAxisTitle',
      'gapWidthPct',
      'overlapPct',
      'valAxisHidden',
      'pointColors',
      'seriesColors',
      'seriesShapes',
    ]
    for (const key of copiedFields) {
      if (input[key] !== undefined) patch[key] = input[key]
    }
    if (input.switchRowCol === true) patch.switchRowCol = true
    const horizontalKinds: Record<string, string> = {
      barH: 'bar',
      barHStacked: 'barStacked',
      barHPercentStacked: 'barPercentStacked',
      barH3D: 'bar3D',
      barH3DStacked: 'bar3DStacked',
      barH3DPercentStacked: 'bar3DPercentStacked',
    }
    if (typeof input.kind === 'string') {
      patch.kind = horizontalKinds[input.kind] ?? input.kind
      if (horizontalKinds[input.kind]) patch.barDir = 'bar'
    }
    if (typeof input.colorScheme === 'string') {
      const selected = chartColorSchemes(session).find((scheme) => scheme.key === input.colorScheme)
      const legacy: Record<string, string[]> = {
        default: [],
        blue: ['#2E75B6', '#4472C4', '#5B9BD5', '#70AD47', '#ED7D31'],
        warm: ['#ED7D31', '#FFC000', '#FF0000', '#C55A11', '#833C00'],
        cool: ['#0070C0', '#00B0F0', '#00B0A0', '#7030A0', '#2E75B6'],
        mono: ['#404040', '#666666', '#888888', '#AAAAAA', '#CCCCCC'],
      }
      if (selected) patch.colorScheme = selected.colors
      else if (legacy[input.colorScheme]) patch.colorScheme = legacy[input.colorScheme]
    }

    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setChart',
          target: { slide: input.slideIndex, el: input.sourceId },
          ...(typeof input.groupId === 'string' ? { group: input.groupId } : {}),
          patch,
        } as Parameters<typeof runTxn>[1]['ops'][number],
      ],
    })
    if (!result.applied) return null
    const rebuilt = materializeSlide(session.opened, input.slideIndex)
    if (!rebuilt) return null
    const rendered = renderSlides(session)[input.slideIndex] ?? null
    const topAfter = session.opened.deck.slides[input.slideIndex]?.elements[topIndex]
    return {
      slide: rendered,
      sourceId: elementAtPath(topAfter)?.id ?? null,
      ...(typeof input.groupId === 'string' && topAfter ? { groupId: topAfter.id } : {}),
    }
  })

  core.register('slides:edit-background', async (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      typeof input?.slideIndex !== 'number' ||
      !Number.isInteger(input.slideIndex) ||
      typeof input.fitWidthPx !== 'number' ||
      !Number.isFinite(input.fitWidthPx) ||
      input.fitWidthPx <= 0
    ) {
      return null
    }
    const slides = session.opened.deck.slides
    const targets =
      input.slideIndex === -1
        ? slides.map((_slide, index) => index)
        : slides[input.slideIndex]
          ? [input.slideIndex]
          : []
    if (targets.length === 0) return null

    if (input.kind === 'image') {
      let source: { bytes: Uint8Array; ext: string } | { mediaPath: string }
      if (input.pick !== false) {
        const selection = await ctx.dialog?.showOpenDialog({
          title: 'Choose background image',
          properties: ['openFile'],
          filters: [
            {
              name: 'Images',
              extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
            },
          ],
        })
        const filePath = selection?.filePaths[0]
        if (!selection || selection.canceled || !filePath) return null
        const ext = extname(filePath).slice(1).toLowerCase()
        if (!ext) return null
        source = { bytes: new Uint8Array(await readFile(filePath)), ext }
      } else {
        const sourceIndex =
          typeof input.sourceSlideIndex === 'number' ? input.sourceSlideIndex : input.slideIndex
        const sourceSlide = slides[sourceIndex]
        if (sourceSlide?.background?.type !== 'image') return null
        source = { mediaPath: sourceSlide.background.mediaRef }
      }
      const before = takeSnapshot(session)
      let landed: string | null = null
      let applied = false
      for (const slideIndex of targets) {
        const result = runTxn(session.opened, {
          ops: [
            {
              op: 'setBackground',
              target: { slide: slideIndex },
              kind: 'image',
              source: landed ? { mediaPath: landed } : source,
              tile: input.mode === 'tile',
            } as Parameters<typeof runTxn>[1]['ops'][number],
          ],
        })
        if (!result.applied) continue
        applied = true
        const path = asRecord(result.records?.[0]?.after)?.mediaPath
        if (typeof path === 'string') landed = path
      }
      if (!applied) return null
      pushSessionHistory(session, before, ctx, options)
      session.dirty = true
    } else {
      let background: Record<string, unknown>
      if (input.kind === 'solid' && typeof input.color === 'string') {
        background = { kind: 'solid', color: input.color }
      } else if (
        input.kind === 'gradient' &&
        typeof input.from === 'string' &&
        typeof input.to === 'string'
      ) {
        background = {
          kind: 'gradient',
          from: input.from,
          to: input.to,
          ...(typeof input.angleDeg === 'number' ? { angleDeg: input.angleDeg } : {}),
          ...(input.radial === true ? { radial: true } : {}),
        }
      } else if (input.kind === 'reset') {
        background = { kind: 'reset' }
      } else if (input.kind === 'graphics' && typeof input.hidden === 'boolean') {
        background = { kind: 'graphics', hidden: input.hidden }
      } else {
        return null
      }
      const result = runSessionTxn(session, ctx, {
        ops: targets.map(
          (slideIndex) =>
            ({
              op: 'setBackground',
              target: { slide: slideIndex },
              ...background,
            }) as Parameters<typeof runTxn>[1]['ops'][number],
        ),
      })
      if (!result.applied) return null
    }
    session.fitWidthPx = input.fitWidthPx
    return slideUpdate(session, slideOrder(session), targets)
  })

  core.register('slides:edit-image-fill', async (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      typeof input?.slideIndex !== 'number' ||
      !Number.isInteger(input.slideIndex) ||
      !session.opened.deck.slides[input.slideIndex] ||
      !Array.isArray(input.targets) ||
      input.targets.length === 0
    ) {
      return null
    }
    let bytes: Uint8Array
    let ext: string
    const source = asRecord(input.source)
    if (source && typeof source.base64 === 'string' && typeof source.ext === 'string') {
      bytes = new Uint8Array(Buffer.from(source.base64, 'base64'))
      ext = source.ext.toLowerCase()
    } else {
      const selection = await ctx.dialog?.showOpenDialog({
        title: 'Choose image fill',
        properties: ['openFile'],
        filters: [
          {
            name: 'Images',
            extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
          },
        ],
      })
      const filePath = selection?.filePaths[0]
      if (!selection || selection.canceled || !filePath) return null
      ext = extname(filePath).slice(1).toLowerCase()
      if (!ext) return null
      bytes = new Uint8Array(await readFile(filePath))
    }
    const targets = input.targets
      .map(asRecord)
      .filter(
        (target): target is Record<string, unknown> =>
          typeof target?.sourceId === 'string' &&
          (target.groupId === undefined || typeof target.groupId === 'string'),
      )
    if (targets.length === 0) return null
    const before = takeSnapshot(session)
    let landed: string | null = null
    let applied = 0
    for (const target of targets) {
      const result = runTxn(session.opened, {
        ops: [
          {
            op: 'setImageFill',
            target: { slide: input.slideIndex, el: target.sourceId },
            source: landed ? { mediaPath: landed } : { bytes, ext },
            tile: input.mode === 'tile',
            ...(typeof target.groupId === 'string' ? { group: target.groupId } : {}),
          } as Parameters<typeof runTxn>[1]['ops'][number],
        ],
      })
      if (!result.applied) continue
      applied += 1
      const path = asRecord(result.records?.[0]?.after)?.mediaPath
      if (typeof path === 'string') landed = path
    }
    if (!applied) return null
    pushSessionHistory(session, before, ctx, options)
    session.dirty = true
    return renderSlides(session)[input.slideIndex] ?? null
  })

  core.register('slides:edit-fill', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      op.fill === undefined
    ) {
      return null
    }
    const fill = normalizeFill(op.fill)
    if (fill === null) return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setFill',
          target: { slide: op.slideIndex, el: op.sourceId },
          fill,
          ...(typeof op.groupId === 'string' ? { group: op.groupId } : {}),
          ...(op.smartArtNode === undefined ? {} : { node: op.smartArtNode }),
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:edit-stroke', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.sourceId !== 'string')
      return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setStroke',
          target: { slide: op.slideIndex, el: op.sourceId },
          stroke: normalizeStroke(op.stroke),
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:edit-table-cell', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      op.paragraphs === undefined
    ) {
      return null
    }
    const cells = Array.isArray(op.cells)
      ? op.cells.map(asRecord).filter((cell): cell is Record<string, unknown> => !!cell)
      : [op]
    if (cells.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ops: cells.map((cell) => ({
        op: 'setTableCell' as const,
        target: { slide: op.slideIndex as number, el: op.sourceId as string },
        row: cell.row,
        col: cell.col,
        paragraphs: op.paragraphs,
      })),
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:add-image-bytes', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.base64 !== 'string' ||
      typeof op.ext !== 'string' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      !session.opened.deck.slides[op.slideIndex]
    ) {
      return null
    }
    const bytes = new Uint8Array(Buffer.from(op.base64, 'base64'))
    const deckSize = session.opened.deck.size
    const scale = op.fitWidthPx / (deckSize.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const natural = asRecord(op.naturalPx)
    let offset: { x: number; y: number; cx: number; cy: number }
    if (
      typeof natural?.width === 'number' &&
      Number.isFinite(natural.width) &&
      natural.width > 0 &&
      typeof natural.height === 'number' &&
      Number.isFinite(natural.height) &&
      natural.height > 0
    ) {
      const dpi = imageDpiFromBytes(bytes)
      const fallbackDpi = process.platform === 'darwin' ? 144 : 96
      const width = (natural.width / (dpi?.x ?? fallbackDpi)) * 72 * EMU_PER_PT
      const height = (natural.height / (dpi?.y ?? fallbackDpi)) * 72 * EMU_PER_PT
      const boxWidth = Math.min(deckSize.cx, 612 * EMU_PER_PT)
      const fit = Math.min(boxWidth / width, deckSize.cy / height)
      let frameScale = Math.min(1, fit)
      const smallerSide = Math.min(width, height) * frameScale
      const minSide = toEmu(24)
      if (smallerSide < minSide && smallerSide > 0) {
        frameScale = Math.min(fit, (frameScale * minSide) / smallerSide)
      }
      const cx = Math.round(width * frameScale)
      const cy = Math.round(height * frameScale)
      const center = asRecord(op.centerPx)
      const centerX =
        typeof center?.x === 'number' && Number.isFinite(center.x)
          ? toEmu(center.x)
          : deckSize.cx / 2
      const centerY =
        typeof center?.y === 'number' && Number.isFinite(center.y)
          ? toEmu(center.y)
          : deckSize.cy / 2
      offset = {
        x: Math.round(centerX - cx / 2),
        y: Math.round(centerY - cy / 2),
        cx,
        cy,
      }
    } else if (
      [op.xPx, op.yPx, op.wPx, op.hPx].every(
        (value) => typeof value === 'number' && Number.isFinite(value),
      )
    ) {
      offset = {
        x: toEmu(op.xPx as number),
        y: toEmu(op.yPx as number),
        cx: Math.max(1, toEmu(op.wPx as number)),
        cy: Math.max(1, toEmu(op.hPx as number)),
      }
    } else {
      const boxWidth = Math.min(deckSize.cx, 612 * EMU_PER_PT)
      const boxHeight = (boxWidth * 3) / 4
      const frameScale = Math.min(1, deckSize.cy / boxHeight)
      const width = Math.round(boxWidth * frameScale)
      const height = Math.round(boxHeight * frameScale)
      const center = asRecord(op.centerPx)
      const centerX =
        typeof center?.x === 'number' && Number.isFinite(center.x)
          ? toEmu(center.x)
          : deckSize.cx / 2
      const centerY =
        typeof center?.y === 'number' && Number.isFinite(center.y)
          ? toEmu(center.y)
          : deckSize.cy / 2
      offset = {
        x: Math.round(centerX - width / 2),
        y: Math.round(centerY - height / 2),
        cx: width,
        cy: height,
      }
    }
    const inserted = insertSlideElement(session, ctx, op.slideIndex, op.fitWidthPx, {
      op: 'addPicture',
      target: { slide: op.slideIndex },
      bytes,
      ext: op.ext,
      offset,
      ...(typeof op.name === 'string' ? { name: op.name } : {}),
    })
    return inserted ?? { error: 'unsupported', ext: op.ext }
  })

  core.register('slides:pick-picture-file', async (_params, ctx) => {
    if (!ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: 'Insert image',
      properties: ['openFile'],
      filters: [
        {
          name: 'Images',
          extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
        },
      ],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    const bytes = await readFile(path)
    return { base64: bytes.toString('base64'), ext: extname(path).slice(1).toLowerCase() }
  })

  core.register('slides:insert-image', async (params, ctx) => {
    const session = active(ctx)
    const values = Array.isArray(params) ? params : [params]
    const slideIndex = values[0]
    const fitWidthPx = values[1]
    if (
      !session ||
      typeof slideIndex !== 'number' ||
      !Number.isInteger(slideIndex) ||
      !session.opened.deck.slides[slideIndex] ||
      typeof fitWidthPx !== 'number' ||
      !Number.isFinite(fitWidthPx) ||
      fitWidthPx <= 0 ||
      !ctx.dialog
    ) {
      return null
    }
    const selection = await ctx.dialog.showOpenDialog({
      title: 'Insert image',
      properties: ['openFile'],
      filters: [
        {
          name: 'Images',
          extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
        },
      ],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    const bytes = await readFile(path)
    const natural = imageSizeFromBytes(bytes)
    return core.invoke(
      'slides:add-image-bytes',
      {
        slideIndex,
        base64: bytes.toString('base64'),
        ext: extname(path).slice(1).toLowerCase(),
        fitWidthPx,
        ...(natural ? { naturalPx: { width: natural.w, height: natural.h } } : {}),
        name: basename(path),
      },
      ctx,
    )
  })

  core.register('slides:pick-model3d', async (_params, ctx) => {
    if (!ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: 'Insert 3D model',
      properties: ['openFile'],
      filters: [{ name: '3D models', extensions: ['glb'] }],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    return { name: basename(path), bytes: new Uint8Array(await readFile(path)) }
  })

  core.register('slides:add-media-bytes', async (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Number.isInteger(op.slideIndex) ||
      !session.opened.deck.slides[op.slideIndex] ||
      (op.kind !== 'video' && op.kind !== 'audio') ||
      typeof op.ext !== 'string' ||
      !/^[a-z0-9]{1,8}$/i.test(op.ext) ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0
    ) {
      return null
    }

    let bytes: Uint8Array
    if (typeof op.path === 'string') {
      if (!options.canReadMediaPath?.(ctx, op.path)) return null
      try {
        bytes = new Uint8Array(await readFile(op.path))
      } catch {
        return null
      }
    } else if (typeof op.base64 === 'string') {
      bytes = new Uint8Array(Buffer.from(op.base64, 'base64'))
    } else {
      return null
    }
    if (bytes.length === 0) return null

    const natural = asRecord(op.natural)
    const center = asRecord(op.centerPx)
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const centerEmu =
      typeof center?.x === 'number' &&
      Number.isFinite(center.x) &&
      typeof center.y === 'number' &&
      Number.isFinite(center.y)
        ? {
            x: Math.round((center.x / scale) * EMU_PER_PX_96),
            y: Math.round((center.y / scale) * EMU_PER_PX_96),
          }
        : undefined
    const naturalSize =
      typeof natural?.width === 'number' &&
      Number.isFinite(natural.width) &&
      natural.width > 0 &&
      typeof natural.height === 'number' &&
      Number.isFinite(natural.height) &&
      natural.height > 0
        ? { width: natural.width, height: natural.height }
        : videoSize(bytes, op.ext)
    const slideSize = {
      width: session.opened.deck.size.cx,
      height: session.opened.deck.size.cy,
    }
    const offset =
      op.kind === 'video'
        ? videoFrame(slideSize, naturalSize, centerEmu)
        : audioFrame(slideSize, centerEmu)
    const result = insertSlideElement(session, ctx, op.slideIndex, op.fitWidthPx, {
      op: 'addMedia',
      target: { slide: op.slideIndex },
      kind: op.kind,
      bytes,
      ext: op.ext.toLowerCase(),
      offset,
      ...(typeof op.name === 'string' && op.name ? { name: op.name } : {}),
    })
    if (!result) return null
    const codec =
      op.kind === 'video' && ['mp4', 'm4v', 'mov'].includes(op.ext.toLowerCase())
        ? unplayableAudioCodec(bytes)
        : null
    const warning =
      op.kind === 'video' && op.ext.toLowerCase() === 'avi'
        ? 'AVI video cannot be played in the presentation. The video file remains embedded.'
        : codec
          ? 'Chromium cannot play the ' + codec + ' audio track in this video.'
          : undefined
    return { ...result, ...(warning ? { warning } : {}) }
  })

  core.register('slides:insert-media', async (params, ctx) => {
    const session = active(ctx)
    const values = Array.isArray(params) ? params : [params]
    const slideIndex = values[0]
    const kind = values[1]
    const fitWidthPx = values[2]
    if (
      !session ||
      typeof slideIndex !== 'number' ||
      !session.opened.deck.slides[slideIndex] ||
      (kind !== 'video' && kind !== 'audio') ||
      typeof fitWidthPx !== 'number' ||
      !Number.isFinite(fitWidthPx) ||
      fitWidthPx <= 0 ||
      !ctx.dialog
    ) {
      return null
    }
    const extensions =
      kind === 'video' ? ['mp4', 'm4v', 'mov', 'webm', 'avi'] : ['mp3', 'wav', 'm4a', 'aac', 'ogg']
    const selection = await ctx.dialog.showOpenDialog({
      title: kind === 'video' ? 'Insert video' : 'Insert audio',
      properties: ['openFile'],
      filters: [{ name: kind === 'video' ? 'Video files' : 'Audio files', extensions }],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    const extension = extname(path).slice(1).toLowerCase()
    if (!extensions.includes(extension)) return null
    const bytes = await readFile(path)
    return core.invoke(
      'slides:add-media-bytes',
      {
        slideIndex,
        kind,
        ext: extension,
        fitWidthPx,
        name: basename(path),
        base64: bytes.toString('base64'),
      },
      ctx,
    )
  })

  core.register('slides:pick-sound-file', async (params, ctx) => {
    if (!ctx.dialog) return null
    const title = typeof params === 'string' ? params : 'Choose sound file'
    const selection = await ctx.dialog.showOpenDialog({
      title,
      properties: ['openFile'],
      filters: [{ name: 'WAV audio', extensions: ['wav'] }],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    const bytes = await readFile(path)
    return { name: basename(path), wavBase64: bytes.toString('base64') }
  })

  core.register('slides:pick-action-file', async (params, ctx) => {
    if (!ctx.dialog) return null
    const values = Array.isArray(params) ? params : [params]
    const kind = values[0] === 'presentation' ? 'presentation' : 'file'
    const labels = asRecord(values[1])
    const title = typeof labels?.title === 'string' ? labels.title : 'Choose file'
    const filter = typeof labels?.filter === 'string' ? labels.filter : 'Presentations'
    const selection = await ctx.dialog.showOpenDialog({
      title,
      properties: ['openFile'],
      ...(kind === 'presentation'
        ? { filters: [{ name: filter, extensions: ['pptx', 'potx'] }] }
        : {}),
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    const pick = { target: pathToFileURL(path).href, name: basename(path) }
    if (kind !== 'presentation') return pick
    try {
      const other = await openPptx(new Uint8Array(await readFile(path)))
      const ids = [
        ...(other.archive.readText('ppt/presentation.xml') ?? '').matchAll(
          /<p:sldId\b[^>]*\bid="(\d+)"/g,
        ),
      ].map((match) => Number(match[1]))
      const titles = readDeckProperties(other).contents.titles
      return {
        ...pick,
        slides: titles,
        ...(ids.length === titles.length ? { slideIds: ids } : {}),
      }
    } catch {
      return pick
    }
  })

  const fontMetrics = () => options.fontMetrics?.() ?? defaultMetrics()
  const pageSpecOf = async (specJson: string, style: unknown, size: unknown) => {
    const slideSize = validSlideSize(size)
    const canvas = slideSize ? canvasForSlideSize(slideSize) : undefined
    const found = extractPageSpecJson(specJson)
    if (!found.ok) return found
    const deckStyle = typeof style === 'string' ? parseDeckStyle(style) : undefined
    const styled = applyDeckStyle(found.value, deckStyle?.ok ? deckStyle.style : undefined)
    const page = await expandPageLayout(styled, {
      fontMetrics: fontMetrics(),
      ...(canvas ? { canvasW: canvas.w, canvasH: canvas.h } : {}),
      ...(slideSize ? { slideSize } : {}),
    })
    return parsePageSpecObject(page, canvas?.w, canvas?.h)
  }

  const saveGeneratedDraft = async (
    session: SlidesSession,
    context: import('@genoffice/api-contract').ApiContext,
    deckName?: unknown,
    mode: 'replace' | 'append' = 'replace',
  ): Promise<void> => {
    try {
      const defaultDir = resolve(options.defaultSaveDir())
      await mkdir(defaultDir, { recursive: true })
      const requested = typeof deckName === 'string' ? deckName : ''
      const safeName = requested
        .replace(/[<>:"/\\|?*\u0000-\u001f]/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
        .replace(/^\.+|\.+$/g, '')
        .slice(0, 40)
      const fileName = (safeName || 'Presentation') + '.pptx'
      const currentPath = session.path ? resolve(session.path) : ''
      const relativeCurrentPath = currentPath ? relative(defaultDir, currentPath) : ''
      const canReuseCurrentPath =
        mode === 'append' &&
        currentPath !== '' &&
        (relativeCurrentPath === '' ||
          (!isAbsolute(relativeCurrentPath) &&
            relativeCurrentPath !== '..' &&
            !relativeCurrentPath.startsWith('..' + sep)))
      const path = canReuseCurrentPath ? currentPath : options.uniquePath(defaultDir, fileName)
      const previousPath = session.path
      await writeDeckFile(session, path)
      session.path = await notifyFileOpened(context, path)
      await recovery.discard(session, previousPath)
      await options.onSaved?.(context, session.path, previousPath)
      recordRecent(session.path)
    } catch {
      // A generated deck remains in the renderer session if draft persistence fails.
    }
  }

  core.register('ai:save-sidecar', async (params, context) => {
    const session = active(context)
    if (!session?.path || !session.path.endsWith('.pptx')) return { ok: false }
    try {
      const sidecarPath = session.path.replace(/\.pptx$/i, '.styleskill.json')
      const serialized = JSON.stringify(params, null, 2)
      if (serialized === undefined) return { ok: false }
      await atomicWriteFile(sidecarPath, Buffer.from(serialized))
      return { ok: true }
    } catch {
      return { ok: false }
    }
  })

  core.register('ai:load-sidecar', async (_params, context) => {
    const path = active(context)?.path
    if (!path || !/\.pptx$/i.test(path)) return null
    try {
      const raw: unknown = JSON.parse(
        await readFile(path.replace(/\.pptx$/i, '.styleskill.json'), 'utf8'),
      )
      const data = asRecord(raw)
      if (typeof data?.styleSkill !== 'string' || !data.styleSkill.trim()) return null
      return {
        styleSkill: data.styleSkill,
        ...(typeof data.topic === 'string' ? { topic: data.topic } : {}),
        ...(typeof data.coreHook === 'string' ? { coreHook: data.coreHook } : {}),
      }
    } catch {
      return null
    }
  })

  core.register('slides:local-page-generate', async (params, context) => {
    const op = asRecord(params)
    const specJson = typeof op?.specJson === 'string' ? op.specJson : ''
    const slideSize = validSlideSize(op?.size)
    const alternates = readPictureAlternates(op?.imageAlternates)
    const canvas = slideSize ? canvasForSlideSize(slideSize) : undefined
    const metrics = fontMetrics()
    try {
      const parsed = await pageSpecOf(specJson, op?.style, slideSize)
      if (!parsed.ok) return { ok: false, error: parsed.error }
      const { bytes, imageFailures } = await buildPagePptx(
        parsed.spec,
        {
          fontMetrics: metrics,
          fetchImage: (picture) =>
            loadWithAlternates(picture, alternates, async (url) => {
              const response = await fetchRemoteImage(url)
              if (!response?.ok) return null
              const image = await readBodyCapped(response, MAX_REMOTE_IMAGE_BYTES)
              const mime = sniffImageMime(image) ?? response.headers.get('content-type') ?? ''
              if (!image.length || !/^image\//i.test(mime)) return null
              const ext = /png/i.test(mime)
                ? 'png'
                : /gif/i.test(mime)
                  ? 'gif'
                  : /webp/i.test(mime)
                    ? 'webp'
                    : /bmp/i.test(mime)
                      ? 'bmp'
                      : 'jpg'
              return { bytes: image, ext }
            }),
          imageDims: (image) => {
            const size = imageSizeFromBytes(image)
            return size ? { width: size.w, height: size.h } : null
          },
        },
        canvas?.w,
        slideSize,
      )
      const directory = join(
        options.userDataDir ?? options.defaultSaveDir(),
        'slides-generated-pages',
      )
      await mkdir(directory, { recursive: true })
      const token = randomUUID()
      const path = join(directory, token + '.pptx')
      await writeFile(path, bytes)
      const owner = rendererStateKey(context)
      if (!owner) return { ok: false, error: 'A renderer id is required.' }
      generatedPages.set(token, { owner, path })
      const review = await reviewBuiltPage(bytes, parsed.spec, {
        metrics,
        names: parsed.names,
      }).catch(() => ({ issues: [], notes: [] }))
      const issues = pageRepairIssues(parsed.warnings, review)
      return {
        ok: true,
        marker: 'genpptx:' + token,
        ...(imageFailures.length ? { imageFailures } : {}),
        ...(issues.length ? { issues, notes: review.notes } : {}),
        ...(pagePatchFirst(parsed.warnings, review) ? { patchFirst: true } : {}),
      }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('slides:local-page-draft', async (params) => {
    const op = asRecord(params)
    const draft = draftPageSpecJson(typeof op?.partial === 'string' ? op.partial : '')
    const fitWidthPx = typeof op?.fitWidthPx === 'number' ? op.fitWidthPx : Number.NaN
    if (!draft || draft.elements <= Number(op?.have) || !(fitWidthPx > 0)) return null
    try {
      const size = validSlideSize(op?.size)
      const parsed = await pageSpecOf(draft.json, op?.style, size)
      if (!parsed.ok) return null
      const metrics = fontMetrics()
      const { bytes } = await buildPagePptx(
        withPicturePlaces(parsed.spec),
        { fontMetrics: metrics, fetchImage: async () => null },
        size ? canvasForSlideSize(size).w : undefined,
        size,
      )
      const opened = await openPptx(bytes)
      const slide = opened.deck.slides[0]
      if (!slide) return null
      promoteSlideBackground(slide, opened.deck.size)
      autofitGeneratedTextBoxes(slide)
      return {
        slide: buildRenderSlide(slide, opened.deck.size, { fitWidthPx, metrics }),
        elements: draft.elements,
      }
    } catch {
      return null
    }
  })

  core.register('slides:land-generated-pages', async (params, context) => {
    const values = Array.isArray(params) ? params : [params]
    const pageMarkers = Array.isArray(values[0])
      ? values[0].filter((marker): marker is string => typeof marker === 'string')
      : []
    const fitWidthPx = values[1]
    const requestedMode = values[2]
    const atIndex = values[3]
    const deckName = values[4]
    const owner = rendererStateKey(context)
    if (
      !owner ||
      pageMarkers.length === 0 ||
      typeof fitWidthPx !== 'number' ||
      !Number.isFinite(fitWidthPx) ||
      fitWidthPx <= 0
    ) {
      return { error: 'Invalid generated slide request.' }
    }
    const mode =
      requestedMode === 'append' || requestedMode === 'replace_at' || requestedMode === 'insert_at'
        ? requestedMode
        : 'replace'
    let session = active(context)
    if (mode !== 'replace' && !session) return { error: 'No presentation is open.' }
    if (mode === 'append' && session!.opened.deck.slides.length === 0) {
      return { error: 'No presentation is open.' }
    }
    if (mode === 'replace_at' || mode === 'insert_at') {
      const total = session!.opened.deck.slides.length
      const indexIsValid =
        typeof atIndex === 'number' &&
        Number.isInteger(atIndex) &&
        atIndex >= 0 &&
        (mode === 'replace_at' ? atIndex < total : atIndex <= total)
      if (!indexIsValid) return { error: 'The slide index is out of range.' }
      if (pageMarkers.length !== 1) {
        return {
          error:
            mode === 'replace_at'
              ? 'Replacing a slide requires one generated page.'
              : 'Inserting a slide requires one generated page.',
        }
      }
    }
    const sources = []
    let lastError: string | undefined
    for (const marker of pageMarkers) {
      const token = marker.startsWith('genpptx:') ? marker.slice('genpptx:'.length) : ''
      const issued = generatedPages.get(token)
      if (!issued || issued.owner !== owner) {
        if (mode !== 'append') return { error: 'unknown generated page marker' }
        lastError = 'unknown generated page marker'
        continue
      }
      try {
        const bytes = new Uint8Array(await readFile(issued.path))
        const source = await extractMergeSlideSource(bytes)
        if (!source) {
          if (mode !== 'append') return { error: 'The generated slide could not be read.' }
          lastError = 'The generated slide could not be read.'
          continue
        }
        sources.push({ bytes, source })
      } catch (error) {
        if (mode !== 'append')
          return { error: error instanceof Error ? error.message : String(error) }
        lastError = error instanceof Error ? error.message : String(error)
      }
    }
    if (sources.length === 0) return { error: lastError ?? 'No generated slides were available.' }

    const state = rendererState(context)
    if (mode === 'replace') {
      const opened = await openPptx(sources[0]!.bytes)
      for (const item of sources.slice(1)) {
        const result = runTxn(opened, {
          ops: [{ op: 'insertSlidePptx', source: item.source }],
        })
        if (!result.applied) return { error: result.failures?.[0]?.error ?? 'Slide merge failed.' }
      }
      session = {
        path: '',
        opened,
        fitWidthPx,
        dirty: true,
        undoStack: [],
        redoStack: [],
      }
      state.session = session
      options.onSessionOpened?.(context, session)
      await saveGeneratedDraft(session, context, deckName, 'replace')
      return openResult(session)
    }

    const beforeCount = session!.opened.deck.slides.length
    const firstIndex = mode === 'append' ? beforeCount : (atIndex as number)
    const ops = sources.map((item, index) => ({
      op: 'insertSlidePptx' as const,
      source: item.source,
      ...(mode === 'append' ? {} : { at: firstIndex + index }),
      ...(mode === 'replace_at' ? { replace: true } : {}),
    }))
    const result = runSessionTxn(session!, context, { isolation: 'per_op', ops })
    const landed = result.records?.length ?? 0
    if (landed === 0)
      return { error: result.failures?.[0]?.error ?? 'No generated slides were added.' }
    session!.fitWidthPx = fitWidthPx
    session!.metaDirty = true
    await saveGeneratedDraft(session!, context, deckName, 'append')
    const resultForRenderer = {
      path: session!.path,
      slides: renderSlides(session!),
      size: { cx: session!.opened.deck.size.cx, cy: session!.opened.deck.size.cy },
      defaultFont: defaultFont(session!),
    }
    if (mode === 'append') {
      const partialFailure =
        lastError ?? (landed < pageMarkers.length ? result.failures?.[0]?.error : undefined)
      return {
        ...resultForRenderer,
        appendedFrom: beforeCount,
        ...(partialFailure ? { fallbackReason: partialFailure } : {}),
      }
    }
    return mode === 'replace_at'
      ? { ...resultForRenderer, replacedIndex: firstIndex }
      : { ...resultForRenderer, insertedIndex: firstIndex }
  })

  core.register('slides:import-outline', async (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.afterIndex !== 'number' ||
      !Number.isFinite(op.afterIndex) ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      !ctx.dialog
    ) {
      return null
    }
    const selection = await ctx.dialog.showOpenDialog({
      title: 'Import outline',
      properties: ['openFile'],
      filters: [{ name: 'Supported outline files', extensions: [...OUTLINE_EXTENSIONS] }],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    const extension = extname(path).slice(1).toLowerCase()
    if (!(OUTLINE_EXTENSIONS as readonly string[]).includes(extension))
      return { error: 'unreadable' }
    let outline
    try {
      const fileInfo = await stat(path)
      if (!fileInfo.isFile() || fileInfo.size > 20 * 1024 * 1024) return { error: 'unreadable' }
      const bytes = await readFile(path)
      const content =
        extension === 'docx'
          ? await docxToText(new Uint8Array(bytes))
          : bytes.toString(extension === 'rtf' ? 'latin1' : 'utf8')
      outline = parseOutline(content, outlineKindFor(extension))
    } catch {
      return { error: 'unreadable' }
    }
    if (outline.length === 0) return { error: 'empty' }

    const beforeCount = session.opened.deck.slides.length
    const first = Math.min(Math.max(op.afterIndex, 0), beforeCount - 1) + 1
    const snapshot = takeSnapshot(session)
    const inserted = insertOutlineSlides(
      session.opened,
      first,
      outline,
      (ops) => runTxn(session.opened, { ops }).applied,
    )
    if (inserted !== 'ok') {
      restoreSnapshot(session, snapshot)
      return { error: 'unreadable' }
    }
    session.fitWidthPx = op.fitWidthPx
    session.dirty = true
    session.metaDirty = true
    pushSessionHistory(session, snapshot, ctx, options)
    return { ...slideUpdate(session), index: first, count: outline.length }
  })

  core.register('slides:pick-export-dir', async (_params, ctx) => {
    if (!ctx.dialog) return null
    const selection = await ctx.dialog.showOpenDialog({
      title: 'Choose export folder',
      buttonLabel: 'Export',
      defaultPath: options.defaultSaveDir(),
      properties: ['openDirectory', 'createDirectory'],
    })
    const path = selection.filePaths[0]
    if (selection.canceled || !path) return null
    rendererState(ctx).exportDirectory = resolve(path)
    return path
  })

  core.register('slides:export-images', async (params, ctx) => {
    const state = rendererState(ctx)
    const op = asRecord(params)
    const images = Array.isArray(op?.pngsBase64) ? op.pngsBase64 : null
    const dir = typeof op?.dir === 'string' ? resolve(op.dir) : ''
    if (
      !images ||
      images.some((image) => typeof image !== 'string') ||
      !dir ||
      dir !== state.exportDirectory
    ) {
      return { ok: false, error: 'Choose an export folder before exporting images.' }
    }
    const extension = op?.format === 'jpg' ? 'jpg' : 'png'
    const requestedBase = typeof op?.baseName === 'string' ? basename(op.baseName) : 'Slides'
    const baseName = requestedBase.replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_').trim() || 'Slides'
    const pad = images.length >= 100 ? 3 : 2
    const paths = images.map((_, index) =>
      join(dir, baseName + '-' + String(index + 1).padStart(pad, '0') + '.' + extension),
    )
    try {
      await mkdir(dir, { recursive: true })
      for (let index = 0; index < images.length; index++) {
        await writeFile(paths[index]!, Buffer.from(images[index] as string, 'base64'))
      }
      return { ok: true, paths }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('slides:pick-export-pdf-path', async (params, ctx) => {
    if (!ctx.dialog) return null
    const defaultName = typeof params === 'string' && params ? basename(params) : 'Slides.pdf'
    const selection = await ctx.dialog.showSaveDialog({
      title: 'Export PDF',
      defaultPath: join(options.defaultSaveDir(), defaultName),
      filters: [{ name: 'PDF', extensions: ['pdf'] }],
    })
    const path = selection.canceled || !selection.filePath ? null : resolve(selection.filePath)
    rendererState(ctx).exportPdfPath = path
    return path
  })

  core.register('slides:export-pdf', async (request, ctx) => {
    if (!options.createPdfWindow) return { ok: false, error: 'PDF renderer is unavailable.' }
    if (!request || typeof request.filePath !== 'string' || !request.filePath) {
      return { ok: false, error: 'Invalid PDF export path.' }
    }
    const path = resolve(request.filePath)
    const jobPath = ctx.headlessExport?.editor === 'slides' && ctx.headlessExport.outputPath
    if (jobPath ? path !== jobPath : path !== rendererState(ctx).exportPdfPath && !options.canExportPdfPath?.(ctx, path)) {
      return { ok: false, error: 'Choose a PDF export path before exporting.' }
    }
    if (
      !Array.isArray(request.pages) ||
      request.pages.length === 0 ||
      !request.pages.every(
        (page) =>
          page &&
          typeof page === 'object' &&
          (('svg' in page && typeof page.svg === 'string') ||
            ('png' in page && typeof page.png === 'string')),
      ) ||
      typeof request.widthPx !== 'number' ||
      typeof request.heightPx !== 'number' ||
      (request.links !== undefined &&
        (!Array.isArray(request.links) ||
          !request.links.every(
            (links) =>
              Array.isArray(links) &&
              links.every(
                (link) =>
                  link &&
                  typeof link.href === 'string' &&
                  [link.x, link.y, link.w, link.h].every(Number.isFinite),
              ),
          ))) ||
      (request.fontCss !== undefined && typeof request.fontCss !== 'string')
    )
      return { ok: false, error: 'Invalid PDF export request.' }
    return exportSlidesPdf({
      ...request,
      filePath: path,
      createWindow: options.createPdfWindow,
      signal: ctx.signal,
      openExportedPdf: async (filePath) => {
        if (jobPath) return
        if (options.onPdfExported) await options.onPdfExported(ctx, filePath)
        else await ctx.openFile?.(filePath)
      },
    })
  })

  core.register('slides:pick-export-video-path', async (params, ctx) => {
    if (!ctx.dialog) return null
    const defaultName = typeof params === 'string' && params ? basename(params) : 'Slides.mp4'
    const selection = await ctx.dialog.showSaveDialog({
      title: 'Export video',
      defaultPath: join(options.defaultSaveDir(), defaultName),
      filters: [{ name: 'MP4 video', extensions: ['mp4'] }],
    })
    const path = selection.canceled || !selection.filePath ? null : resolve(selection.filePath)
    rendererState(ctx).exportVideoPath = path
    return path
  })

  const closeVideoFilesFor = async (owner: string, discard: boolean): Promise<void> => {
    for (const [id, entry] of videoFiles) {
      if (entry.owner !== owner) continue
      videoFiles.delete(id)
      await entry.file.close().catch(() => {})
      if (discard) await unlink(entry.path).catch(() => {})
    }
  }

  core.register('slides:video-file-open', async (params, ctx) => {
    const state = rendererState(ctx)
    const path = typeof params === 'string' ? resolve(params) : ''
    const owner = rendererStateKey(ctx)
    if (!path || !owner || !state.exportVideoPath || path !== state.exportVideoPath) {
      throw new Error('Choose a video export path before opening the output file.')
    }
    await closeVideoFilesFor(owner, true)
    const file = await open(path, 'w')
    const id = nextVideoFileId++
    videoFiles.set(id, { owner, path, file })
    ctx.signal?.addEventListener('abort', () => void closeVideoFilesFor(owner, true), {
      once: true,
    })
    return id
  })

  core.register('slides:video-file-write', async (params, ctx) => {
    const op = asRecord(params)
    const owner = rendererStateKey(ctx)
    const id = op?.id
    const position = op?.position
    const data = op?.data
    if (
      !owner ||
      typeof id !== 'number' ||
      !Number.isInteger(id) ||
      typeof position !== 'number' ||
      !Number.isSafeInteger(position) ||
      position < 0 ||
      !(data instanceof Uint8Array)
    ) {
      throw new Error('Invalid video export write.')
    }
    const entry = videoFiles.get(id)
    if (!entry || entry.owner !== owner) throw new Error('video export: file handle closed')
    let written = 0
    while (written < data.byteLength) {
      const result = await entry.file.write(
        data,
        written,
        data.byteLength - written,
        position + written,
      )
      if (result.bytesWritten === 0) throw new Error('video export: file write made no progress')
      written += result.bytesWritten
    }
  })

  core.register('slides:video-file-close', async (params, ctx) => {
    const values = Array.isArray(params) ? params : [params]
    const id = values[0]
    const discard = values[1] === true
    const owner = rendererStateKey(ctx)
    if (typeof id !== 'number' || !Number.isInteger(id) || !owner) return
    const entry = videoFiles.get(id)
    if (!entry || entry.owner !== owner) return
    videoFiles.delete(id)
    await entry.file.close()
    if (discard) await unlink(entry.path).catch(() => {})
    const state = rendererState(ctx)
    if (state.exportVideoPath === entry.path) state.exportVideoPath = null
  })

  core.register('slides:save-picture', async (params, ctx) => {
    const op = asRecord(params)
    if (!ctx.dialog || typeof op?.pngBase64 !== 'string') return { ok: false }
    const defaultName =
      typeof op.defaultName === 'string' && op.defaultName.trim()
        ? basename(op.defaultName.trim())
        : 'Picture'
    const selection = await ctx.dialog.showSaveDialog({
      title: 'Save picture',
      defaultPath: join(options.defaultSaveDir(), defaultName + '.png'),
      filters: [{ name: 'PNG image', extensions: ['png'] }],
    })
    if (selection.canceled || !selection.filePath) return { ok: false }
    try {
      await mkdir(dirname(selection.filePath), { recursive: true })
      await writeFile(selection.filePath, Buffer.from(op.pngBase64, 'base64'))
      return { ok: true, path: selection.filePath }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('slides:add-ink', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !session.opened.deck.slides[op.slideIndex] ||
      typeof op.base64 !== 'string' ||
      typeof op.payload !== 'string' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      ![op.xPx, op.yPx, op.wPx, op.hPx].every(
        (value) => typeof value === 'number' && Number.isFinite(value),
      )
    ) {
      return null
    }
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    return insertSlideElement(session, ctx, op.slideIndex, op.fitWidthPx, {
      op: 'addPicture',
      target: { slide: op.slideIndex },
      bytes: new Uint8Array(Buffer.from(op.base64, 'base64')),
      ext: 'png',
      offset: {
        x: toEmu(op.xPx as number),
        y: toEmu(op.yPx as number),
        cx: Math.max(1, toEmu(op.wPx as number)),
        cy: Math.max(1, toEmu(op.hPx as number)),
      },
      name: `aislides-ink ${Date.now().toString(36)}`,
      descr: op.payload,
    })
  })

  core.register('slides:replace-ink', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      typeof input?.slideIndex !== 'number' ||
      !session.opened.deck.slides[input.slideIndex] ||
      !Array.isArray(input.remove) ||
      input.remove.length === 0 ||
      !input.remove.every((id) => typeof id === 'string') ||
      !Array.isArray(input.add) ||
      typeof input.fitWidthPx !== 'number' ||
      !Number.isFinite(input.fitWidthPx) ||
      input.fitWidthPx <= 0
    ) {
      return null
    }
    const scale = input.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const addOps = input.add.flatMap((value, index) => {
      const ink = asRecord(value)
      if (
        !ink ||
        typeof ink.base64 !== 'string' ||
        typeof ink.payload !== 'string' ||
        ![ink.xPx, ink.yPx, ink.wPx, ink.hPx].every(
          (coordinate) => typeof coordinate === 'number' && Number.isFinite(coordinate),
        )
      ) {
        return []
      }
      return [
        {
          op: 'addPicture',
          target: { slide: input.slideIndex },
          bytes: new Uint8Array(Buffer.from(ink.base64, 'base64')),
          ext: 'png',
          offset: {
            x: toEmu(ink.xPx as number),
            y: toEmu(ink.yPx as number),
            cx: Math.max(1, toEmu(ink.wPx as number)),
            cy: Math.max(1, toEmu(ink.hPx as number)),
          },
          name: `aislides-ink ${Date.now().toString(36)}${index.toString(36)}`,
          descr: ink.payload,
        } as Parameters<typeof runTxn>[1]['ops'][number],
      ]
    })
    const strokeOps = (Array.isArray(input.strokes) ? input.strokes : []).flatMap((value) => {
      const ink = asRecord(value)
      if (!ink || typeof ink.base64 !== 'string' || !Array.isArray(ink.points)) return []
      if (!ink.points.every((point) => typeof point === 'number' && Number.isFinite(point)))
        return []
      return [
        {
          op: 'addInk',
          target: { slide: input.slideIndex },
          points: ink.points.map((point) =>
            Math.round(((point as number) / scale) * EMU_PER_PX_96),
          ),
          color: ink.color,
          tool: ink.tool,
          ...(ink.brush ? { brush: ink.brush } : {}),
          picture: new Uint8Array(Buffer.from(ink.base64, 'base64')),
        } as Parameters<typeof runTxn>[1]['ops'][number],
      ]
    })
    const operations: Parameters<typeof runTxn>[1]['ops'] = [
      ...input.remove.map((id) => ({
        op: 'deleteElement' as const,
        target: { slide: input.slideIndex as number, el: id as string },
      })),
      ...addOps,
      ...strokeOps,
    ]
    const result = runSessionTxn(session, ctx, { ops: operations })
    if (!result.applied) return null
    session.fitWidthPx = input.fitWidthPx
    return renderSlides(session)[input.slideIndex] ?? null
  })

  core.register('slides:add-ink-to-slides', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      !Array.isArray(input?.slides) ||
      typeof input.fitWidthPx !== 'number' ||
      !Number.isFinite(input.fitWidthPx) ||
      input.fitWidthPx <= 0
    ) {
      return null
    }
    const scale = input.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const operations = input.slides.flatMap((value) => {
      const item = asRecord(value)
      const ink = asRecord(item?.ink)
      if (
        !item ||
        typeof item.slideIndex !== 'number' ||
        !session.opened.deck.slides[item.slideIndex] ||
        !ink ||
        typeof ink.base64 !== 'string' ||
        !Array.isArray(ink.strokes) ||
        ink.strokes.length === 0
      ) {
        return []
      }
      const strokes = ink.strokes
        .map(asRecord)
        .filter(
          (stroke): stroke is Record<string, unknown> =>
            !!stroke &&
            Array.isArray(stroke.points) &&
            stroke.points.every((point) => typeof point === 'number' && Number.isFinite(point)),
        )
      if (strokes.length !== ink.strokes.length) return []
      return [
        {
          op: 'addInk',
          target: { slide: item.slideIndex },
          strokes: strokes.map((stroke) => ({
            ...stroke,
            points: (stroke.points as number[]).map((point) =>
              Math.round((point / scale) * EMU_PER_PX_96),
            ),
          })),
          picture: new Uint8Array(Buffer.from(ink.base64, 'base64')),
        } as Parameters<typeof runTxn>[1]['ops'][number],
      ]
    })
    if (operations.length === 0) return null
    const result = runSessionTxn(session, ctx, { ops: operations })
    if (!result.applied) return null
    session.fitWidthPx = input.fitWidthPx
    return renderSlides(session)
  })

  core.register('slides:delete-ink', (params, ctx) => {
    const session = active(ctx)
    const targets = Array.isArray(params) ? params : []
    if (!session) return null
    const operations = targets.flatMap((value) => {
      const target = asRecord(value)
      if (
        !target ||
        typeof target.slideIndex !== 'number' ||
        !Array.isArray(target.sourceIds) ||
        !target.sourceIds.every((id) => typeof id === 'string')
      ) {
        return []
      }
      return target.sourceIds.map(
        (id) =>
          ({
            op: 'deleteElement',
            target: { slide: target.slideIndex, el: id },
          }) as Parameters<typeof runTxn>[1]['ops'][number],
      )
    })
    if (!operations.length) return null
    const result = runSessionTxn(session, ctx, { ops: operations })
    return result.applied ? renderSlides(session) : null
  })

  core.register('slides:add-chart', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.kind !== 'string' ||
      !Array.isArray(op.categories) ||
      !Array.isArray(op.series) ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      ![op.xPx, op.yPx, op.wPx, op.hPx].every(
        (value) => typeof value === 'number' && Number.isFinite(value),
      )
    ) {
      return null
    }
    const horizontalKinds: Record<string, string> = {
      barH: 'bar',
      barHStacked: 'barStacked',
      barHPercentStacked: 'barPercentStacked',
      barH3D: 'bar3D',
      barH3DStacked: 'bar3DStacked',
      barH3DPercentStacked: 'bar3DPercentStacked',
    }
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const kind = horizontalKinds[op.kind] ?? op.kind
    return insertSlideElement(session, ctx, op.slideIndex, op.fitWidthPx, {
      op: 'addChart',
      target: { slide: op.slideIndex },
      kind,
      ...(horizontalKinds[op.kind] ? { barDir: 'bar' } : {}),
      ...(typeof op.title === 'string' && op.title ? { title: op.title } : {}),
      ...(op.gridlines === true ? { gridlines: true } : {}),
      ...(typeof op.gapWidthPct === 'number' ? { gapWidthPct: op.gapWidthPct } : {}),
      ...(typeof op.overlapPct === 'number' ? { overlapPct: op.overlapPct } : {}),
      ...(op.catAxisTickOut === true ? { catAxisTickOut: true } : {}),
      categories: op.categories,
      series: op.series,
      offset: {
        x: toEmu(op.xPx as number),
        y: toEmu(op.yPx as number),
        cx: toEmu(op.wPx as number),
        cy: toEmu(op.hPx as number),
      },
    })
  })

  core.register('slides:add-smartart', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.layout !== 'string' ||
      !Array.isArray(op.items) ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      ![op.xPx, op.yPx, op.wPx, op.hPx].every(
        (value) => typeof value === 'number' && Number.isFinite(value),
      )
    ) {
      return null
    }
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    return insertSlideElement(session, ctx, op.slideIndex, op.fitWidthPx, {
      op: 'addSmartArt',
      target: { slide: op.slideIndex },
      layout: op.layout,
      items: op.items,
      ...(realDiagramLayout(op.layout) ? { real: true } : {}),
      offset: {
        x: toEmu(op.xPx as number),
        y: toEmu(op.yPx as number),
        cx: toEmu(op.wPx as number),
        cy: toEmu(op.hPx as number),
      },
    })
  })

  core.register('slides:replace-picture-bytes', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.base64 !== 'string' ||
      typeof op.ext !== 'string'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'replacePicture',
          target: { slide: op.slideIndex, el: op.sourceId },
          bytes: new Uint8Array(Buffer.from(op.base64, 'base64')),
          ext: op.ext,
          ...(op.keepSrcRect === true ? { keepSrcRect: true } : {}),
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:edit-picture-opacity', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.opacity !== 'number' ||
      !Number.isFinite(op.opacity)
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setPictureOpacity',
          target: { slide: op.slideIndex, el: op.sourceId },
          opacity: op.opacity,
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:edit-picture-src-rect', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.sourceId !== 'string')
      return null
    const fitWidthPx = typeof op.fitWidthPx === 'number' ? op.fitWidthPx : null
    let box: { x: number; y: number; cx: number; cy: number } | null = null
    const boxPx = asRecord(op.boxPx)
    if (boxPx && fitWidthPx && fitWidthPx > 0) {
      const scale = fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
      const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
      if (
        [boxPx.x, boxPx.y, boxPx.w, boxPx.h].every(
          (value) => typeof value === 'number' && Number.isFinite(value),
        )
      ) {
        box = {
          x: toEmu(boxPx.x as number),
          y: toEmu(boxPx.y as number),
          cx: toEmu(boxPx.w as number),
          cy: toEmu(boxPx.h as number),
        }
      }
    }
    const groupId = typeof op.groupId === 'string' ? op.groupId : undefined
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: op.slideIndex, el: op.sourceId },
          srcRect: op.srcRect,
          ...(!groupId && box ? { box } : {}),
          ...(groupId ? { group: groupId, ...(op.frame ? { frame: op.frame } : {}) } : {}),
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:edit-picture-src-rects', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      !Array.isArray(op.items)
    ) {
      return null
    }
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const ops = op.items.flatMap((value) => {
      const item = asRecord(value)
      if (typeof item?.sourceId !== 'string') return []
      const groupId = typeof item.groupId === 'string' ? item.groupId : undefined
      const boxPx = asRecord(item.boxPx)
      const box =
        !groupId &&
        boxPx &&
        [boxPx.x, boxPx.y, boxPx.w, boxPx.h].every(
          (entry) => typeof entry === 'number' && Number.isFinite(entry),
        )
          ? {
              x: toEmu(boxPx.x as number),
              y: toEmu(boxPx.y as number),
              cx: toEmu(boxPx.w as number),
              cy: toEmu(boxPx.h as number),
            }
          : null
      return [
        {
          op: 'setPictureSrcRect' as const,
          target: { slide: op.slideIndex as number, el: item.sourceId },
          srcRect: item.srcRect,
          ...(box ? { box } : {}),
          ...(groupId ? { group: groupId, ...(item.frame ? { frame: item.frame } : {}) } : {}),
        },
      ]
    })
    if (ops.length === 0) return null
    const result = runSessionTxn(session, ctx, { ops })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:format-picture', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const patch = asRecord(op?.patch)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      !patch
    ) {
      return null
    }
    let picturePatch: Record<string, unknown> = patch
    if (op.sizeFromImage === true && asRecord(patch.size)) {
      const size = asRecord(patch.size)!
      const element = session.opened.deck.slides[op.slideIndex]?.elements.find(
        (candidate) => candidate.id === op.sourceId,
      )
      const bytes =
        element?.type === 'picture' ? session.opened.archive.readBytes(element.mediaRef) : null
      const natural = bytes ? imageSizeFromBytes(bytes) : null
      if (natural && typeof size.cx === 'number') {
        picturePatch = {
          ...patch,
          size: { ...size, cy: Math.round((size.cx * natural.h) / natural.w) },
        }
      }
    }
    const targets = Array.isArray(op.targets) ? op.targets : [{ sourceId: op.sourceId }]
    const normalizedTargets = targets.flatMap((value) => {
      const target = asRecord(value)
      return typeof target?.sourceId === 'string'
        ? [
            {
              el: target.sourceId,
              ...(typeof target.groupId === 'string' ? { group: target.groupId } : {}),
              ...(target.baked ? { baked: target.baked } : {}),
              ...(target.imageEffects !== undefined ? { imageEffects: target.imageEffects } : {}),
            },
          ]
        : []
    })
    if (normalizedTargets.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'formatPicture',
          target: { slide: op.slideIndex, el: normalizedTargets[0]!.el },
          targets: normalizedTargets,
          patch: picturePatch,
        },
      ],
    })
    if (!result.applied) return null
    const after = asRecord(result.records?.[0]?.after)
    const slide = renderSlides(session)[op.slideIndex]
    if (!slide || typeof after?.elementId !== 'string' || !Array.isArray(after.targets)) return null
    return {
      slide,
      sourceId: after.elementId,
      targets: after.targets.flatMap((value) => {
        const target = asRecord(value)
        return typeof target?.elementId === 'string'
          ? [
              {
                sourceId: target.elementId,
                ...(typeof target.groupId === 'string' ? { groupId: target.groupId } : {}),
              },
            ]
          : []
      }),
    }
  })

  core.register('slides:edit-table-style', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      !session.opened.deck.slides[op.slideIndex]
    ) {
      return null
    }
    const slide = session.opened.deck.slides[op.slideIndex]!
    const elementIndex = slide.elements.findIndex((element) =>
      matchesElementRef(element, op.sourceId as string),
    )
    const style = { ...op }
    delete style.slideIndex
    delete style.sourceId
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setTableStyle',
          target: { slide: op.slideIndex, el: op.sourceId },
          ...style,
        },
      ],
    })
    if (!result.applied) return null
    const reparsed = materializeSlide(session.opened, op.slideIndex)
    if (!reparsed) return null
    session.opened.deck.slides[op.slideIndex] = reparsed
    options.onSessionChanged?.(ctx, session)
    return {
      slide: renderSlides(session)[op.slideIndex] ?? null,
      sourceId: session.opened.deck.slides[op.slideIndex]?.elements[elementIndex]?.id ?? null,
    }
  })

  core.register('slides:add-model3d', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const inputBytes = op?.bytes
    const bytes =
      inputBytes instanceof Uint8Array
        ? inputBytes
        : typeof inputBytes === 'string'
          ? new Uint8Array(Buffer.from(inputBytes, 'base64'))
          : null
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !session.opened.deck.slides[op.slideIndex] ||
      !bytes ||
      typeof op.name !== 'string' ||
      typeof op.aspect !== 'number' ||
      !Number.isFinite(op.aspect) ||
      op.aspect <= 0 ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0
    ) {
      return null
    }
    const deckSize = session.opened.deck.size
    const cy = Math.round(deckSize.cy * 0.5)
    const cx = Math.round(cy * op.aspect)
    return insertSlideElement(session, ctx, op.slideIndex, op.fitWidthPx, {
      op: 'addModel3d',
      target: { slide: op.slideIndex },
      bytes,
      ext: 'glb',
      ...(typeof op.posterBase64 === 'string' && op.posterBase64
        ? {
            poster: {
              bytes: new Uint8Array(Buffer.from(op.posterBase64, 'base64')),
              ext: 'png',
            },
          }
        : {}),
      offset: {
        x: Math.round((deckSize.cx - cx) / 2),
        y: Math.round((deckSize.cy - cy) / 2),
        cx,
        cy,
      },
      name: op.name,
    })
  })

  core.register('slides:add-table', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Number.isInteger(op.slideIndex) ||
      typeof op.rows !== 'number' ||
      !Number.isInteger(op.rows) ||
      typeof op.cols !== 'number' ||
      !Number.isInteger(op.cols) ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      ![op.xPx, op.yPx, op.wPx, op.hPx].every(
        (value) => typeof value === 'number' && Number.isFinite(value),
      )
    ) {
      return null
    }
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (value: number) => Math.round((value / scale) * EMU_PER_PX_96)
    const rowHeight =
      typeof op.rowHeightEmu === 'number' && op.rowHeightEmu > 0
        ? Math.round(op.rowHeightEmu)
        : null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'addTable',
          target: { slide: op.slideIndex },
          rows: op.rows,
          cols: op.cols,
          offset: {
            x: toEmu(op.xPx as number),
            y: toEmu(op.yPx as number),
            cx: toEmu(op.wPx as number),
            cy: rowHeight ? rowHeight * op.rows : toEmu(op.hPx as number),
          },
          ...(rowHeight ? { rowHeightsEmu: Array.from({ length: op.rows }, () => rowHeight) } : {}),
        },
      ],
    })
    if (!result.applied) return null
    session.fitWidthPx = op.fitWidthPx
    const sourceId = result.records?.[0]?.created?.[0]
    const slide = renderSlides(session)[op.slideIndex]
    return slide && sourceId ? { slide, sourceId } : null
  })

  core.register('slides:table-merge', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.kind !== 'string'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'tableMerge',
          target: { slide: op.slideIndex, el: op.sourceId },
          kind: op.kind,
          row: op.row,
          col: op.col,
          ...(op.kind === 'merge-range' ? { row2: op.row2, col2: op.col2 } : {}),
          ...(op.kind === 'split' && op.cols !== undefined ? { cols: op.cols } : {}),
          ...(op.kind === 'split' && op.rows !== undefined ? { rows: op.rows } : {}),
          ...(op.kind === 'split' && op.cells ? { cells: op.cells } : {}),
        },
      ],
    })
    if (!result.applied) return null
    const after = asRecord(result.records?.[0]?.after)
    const slide = renderSlides(session)[op.slideIndex]
    return slide && typeof after?.elementId === 'string'
      ? { slide, sourceId: after.elementId }
      : null
  })

  core.register('slides:table-structure', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.kind !== 'string' ||
      typeof op.index !== 'number'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'tableStructure',
          target: { slide: op.slideIndex, el: op.sourceId },
          kind: op.kind,
          index: op.index,
          ...(op.before === true ? { before: true } : {}),
          ...(typeof op.count === 'number' && op.count !== 0 ? { count: op.count } : {}),
        },
      ],
    })
    if (!result.applied) return null
    const after = asRecord(result.records?.[0]?.after)
    const slide = renderSlides(session)[op.slideIndex]
    return slide && typeof after?.elementId === 'string'
      ? { slide, sourceId: after.elementId }
      : null
  })

  core.register('slides:set-table-row-height', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      typeof op.hPx !== 'number' ||
      !Number.isFinite(op.hPx)
    ) {
      return null
    }
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    const rows = Array.isArray(op.rows) ? op.rows : [op.row]
    const result = runSessionTxn(session, ctx, {
      ops: rows.map((row) => ({
        op: 'setTableRowHeight' as const,
        target: { slide: op.slideIndex as number, el: op.sourceId as string },
        row,
        hEmu: ((op.hPx as number) / scale) * EMU_PER_PX_96,
      })),
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:set-table-cell-anchor', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.anchor !== 'string'
    ) {
      return null
    }
    const cells = Array.isArray(op.cells) ? op.cells : [{ row: op.row, col: op.col }]
    const result = runSessionTxn(session, ctx, {
      ops: cells.map((cell) => {
        const coordinates = asRecord(cell)
        return {
          op: 'setTableCellAnchor' as const,
          target: { slide: op.slideIndex as number, el: op.sourceId as string },
          row: coordinates?.row,
          col: coordinates?.col,
          anchor: op.anchor as string,
          ...(op.centered !== undefined ? { centered: op.centered } : {}),
        }
      }),
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:set-table-cell-margins', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      !Array.isArray(op.cells)
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setTableCellMargins',
          target: { slide: op.slideIndex, el: op.sourceId },
          cells: op.cells,
          margins: op.margins,
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:set-table-cell-vert', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      !Array.isArray(op.cells) ||
      typeof op.vert !== 'string'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setTableCellTextDirection',
          target: { slide: op.slideIndex, el: op.sourceId },
          cells: op.cells,
          vert: op.vert,
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:set-table-col-width', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      typeof op.wPx !== 'number' ||
      !Number.isFinite(op.wPx)
    ) {
      return null
    }
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const cols = Array.isArray(op.cols) ? op.cols : [op.col]
    const result = runSessionTxn(session, ctx, {
      ops: cols.map((col) => ({
        op: 'setTableColWidth' as const,
        target: { slide: op.slideIndex as number, el: op.sourceId as string },
        col,
        wEmu: ((op.wPx as number) / scale) * EMU_PER_PX_96,
      })),
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:distribute-table', (params, ctx) => {
    const session = active(ctx)
    const input = asRecord(params)
    if (
      !session ||
      typeof input?.slideIndex !== 'number' ||
      typeof input.sourceId !== 'string' ||
      (input.axis !== 'rows' && input.axis !== 'cols') ||
      typeof input.from !== 'number' ||
      typeof input.to !== 'number' ||
      !Number.isInteger(input.from) ||
      !Number.isInteger(input.to)
    ) {
      return null
    }
    const elements = session.opened.deck.slides[input.slideIndex]?.elements
    const table = elements?.find((element) => matchesElementRef(element, input.sourceId as string))
    if (table?.type !== 'table') return null
    const values = asRecord(table)?.[input.axis === 'rows' ? 'rowHeights' : 'colWidths']
    if (!Array.isArray(values)) return null
    const selected = values.slice(input.from, input.to + 1)
    if (selected.length < 2 || !selected.every((value) => typeof value === 'number')) return null
    const each = selected.reduce((sum, value) => sum + (value as number), 0) / selected.length
    const target = { slide: input.slideIndex, el: input.sourceId }
    const result = runSessionTxn(session, ctx, {
      ops: selected.map(
        (_value, index) =>
          (input.axis === 'rows'
            ? { op: 'setTableRowHeight', target, row: (input.from as number) + index, hEmu: each }
            : {
                op: 'setTableColWidth',
                target,
                col: (input.from as number) + index,
                wEmu: each,
              }) as Parameters<typeof runTxn>[1]['ops'][number],
      ),
    })
    return result.applied ? (renderSlides(session)[input.slideIndex] ?? null) : null
  })

  core.register('slides:group-elements', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Array.isArray(op.sourceIds) ||
      !op.sourceIds.every((id) => typeof id === 'string')
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'groupElements', target: { slide: op.slideIndex }, els: op.sourceIds }],
    })
    if (!result.applied) return null
    const slide = renderSlides(session)[op.slideIndex]
    const groupId = result.records?.[0]?.created?.[0]
    return slide && groupId ? { slide, groupId } : null
  })

  core.register('slides:ungroup-element', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.sourceId !== 'string')
      return null
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'ungroupElement', target: { slide: op.slideIndex, el: op.sourceId } }],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:merge-shapes', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Array.isArray(op.ids) ||
      !op.ids.every((id) => typeof id === 'string') ||
      typeof op.mode !== 'string'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [{ op: 'mergeShapes', target: { slide: op.slideIndex }, ids: op.ids, mode: op.mode }],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:convert-to-smartart', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.layout !== 'string'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'convertToSmartArt',
          target: { slide: op.slideIndex, el: op.sourceId },
          layout: op.layout,
          ...(realDiagramLayout(op.layout) ? { real: true } : {}),
        },
      ],
    })
    const sourceId = result.records?.[0]?.created?.[0]
    const slide = sourceId ? renderSlides(session)[op.slideIndex] : null
    return slide && sourceId ? { slide, sourceId } : null
  })

  core.register('slides:smartart-edit', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const edit = asRecord(op?.edit)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      !edit ||
      typeof edit.kind !== 'string'
    ) {
      return null
    }
    const target = { slide: op.slideIndex, el: op.sourceId }
    let txnOp: Record<string, unknown>
    switch (edit.kind) {
      case 'node':
        txnOp = {
          op: 'editSmartArtNode',
          target,
          action: edit.action,
          node: edit.node,
          ...(edit.id ? { id: edit.id } : {}),
          ...(edit.text !== undefined ? { text: edit.text } : {}),
          ...(edit.keepChildren ? { keepChildren: true } : {}),
        }
        break
      case 'layout':
        txnOp = { op: 'setSmartArtLayout', target, layout: edit.layout }
        break
      case 'colors':
        txnOp = { op: 'setSmartArtColors', target, colors: edit.colors }
        break
      case 'recolorPictures':
        txnOp = { op: 'setSmartArtColors', target, recolorPictures: edit.on }
        break
      case 'style':
        txnOp = { op: 'setSmartArtStyle', target, style: edit.style }
        break
      case 'direction':
        txnOp = { op: 'setSmartArtDirection', target, rtl: edit.rtl }
        break
      case 'branch':
        txnOp = { op: 'setSmartArtBranch', target, node: edit.node, branch: edit.branch }
        break
      case 'reset':
        txnOp = { op: 'resetSmartArt', target }
        break
      case 'picture':
        txnOp = {
          op: 'setSmartArtPicture',
          target,
          ...(edit.node ? { node: edit.node } : {}),
          ...(edit.remove
            ? { remove: true }
            : {
                bytes: new Uint8Array(Buffer.from(String(edit.base64 ?? ''), 'base64')),
                ext: edit.ext,
              }),
        }
        break
      case 'convert':
        txnOp = { op: 'convertSmartArt', target, to: edit.to }
        break
      default:
        return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [txnOp as Parameters<typeof runTxn>[1]['ops'][number]],
    })
    if (!result.applied) return null
    const record = result.records?.[0]
    const after = asRecord(record?.after)
    const sourceId = record?.created?.[0] ?? after?.elementId
    const slide = sourceId ? renderSlides(session)[op.slideIndex] : null
    return slide && typeof sourceId === 'string'
      ? { slide, sourceId, ...(Array.isArray(after?.node) ? { node: after.node } : {}) }
      : null
  })

  core.register('slides:set-link', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const target = op?.target
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      (target !== null && target !== undefined && typeof target !== 'object')
    ) {
      return null
    }
    const link = asRecord(target)
    if (
      link?.kind === 'url' &&
      safeExternalUrl(link.url, { allowedProtocols: ['http:', 'https:', 'mailto:'] }) === null
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setLink',
          target: { slide: op.slideIndex, el: op.sourceId },
          link: target,
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:set-effects', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number') return null
    const targets = Array.isArray(op.targets) ? op.targets : [{ sourceId: op.sourceId }]
    const effects = asRecord(op.effects)
    if (!effects) return null
    const txnOps = targets.flatMap((value) => {
      const target = asRecord(value)
      return typeof target?.sourceId === 'string'
        ? [
            {
              op: 'setEffects' as const,
              target: { slide: op.slideIndex as number, el: target.sourceId },
              effects,
              ...(typeof target.groupId === 'string' ? { group: target.groupId } : {}),
            },
          ]
        : []
    })
    if (txnOps.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ...(txnOps.length > 1 ? { isolation: 'per_op' as const } : {}),
      ops: txnOps as Parameters<typeof runTxn>[1]['ops'],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:set-text-effects', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const effects = asRecord(op?.effects)
    if (!session || typeof op?.slideIndex !== 'number' || !Array.isArray(op.targets) || !effects) {
      return null
    }
    const font = {
      shadow: effects.shadow,
      glow: effects.glow,
      reflection: effects.reflection,
    }
    const hasFontEffects =
      effects.shadow !== undefined || effects.glow !== undefined || effects.reflection !== undefined
    const props = {
      ...(effects.warp !== undefined ? { warp: effects.warp } : {}),
      ...(effects.camera !== undefined ||
      effects.bevel !== undefined ||
      effects.extrusion !== undefined
        ? {
            text3d: {
              ...(effects.camera !== undefined ? { camera: effects.camera } : {}),
              ...(effects.bevel !== undefined ? { bevel: effects.bevel } : {}),
              ...(effects.extrusion !== undefined ? { extrusion: effects.extrusion } : {}),
            },
          }
        : {}),
    }
    const hasBodyEffects = Object.keys(props).length > 0
    const txnOps = op.targets.flatMap((value) => {
      const target = asRecord(value)
      if (typeof target?.sourceId !== 'string') return []
      const at = {
        target: { slide: op.slideIndex as number, el: target.sourceId },
        ...(typeof target.groupId === 'string' ? { group: target.groupId } : {}),
      }
      return [
        ...(hasFontEffects ? [{ op: 'setFont' as const, ...at, font }] : []),
        ...(hasBodyEffects ? [{ op: 'setTextBodyProps' as const, ...at, props }] : []),
      ]
    })
    if (txnOps.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      isolation: 'per_op',
      ops: txnOps as Parameters<typeof runTxn>[1]['ops'],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:reroute-connectors', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Array.isArray(op.targets) ||
      !op.targets.every((target) => typeof asRecord(target)?.sourceId === 'string')
    ) {
      return null
    }
    const txnOps = op.targets.flatMap((value) => {
      const target = asRecord(value)
      return typeof target?.sourceId === 'string'
        ? [
            {
              op: 'rerouteConnectors' as const,
              target: { slide: op.slideIndex as number, el: target.sourceId },
              ...(typeof target.groupId === 'string' ? { group: target.groupId } : {}),
            },
          ]
        : []
    })
    if (txnOps.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ...(txnOps.length > 1 ? { isolation: 'per_op' as const } : {}),
      ops: txnOps,
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:apply-transition-to-all', (params, ctx) => {
    const session = active(ctx)
    const slideIndex = typeof params === 'number' ? params : -1
    const slides = session?.opened.deck.slides
    if (!session || !slides?.[slideIndex] || slides.length < 2) return false
    const result = runSessionTxn(session, ctx, {
      ops: slides.flatMap((_, index) =>
        index === slideIndex
          ? []
          : [{ op: 'copyTransition' as const, target: { slide: index }, from: slideIndex }],
      ),
    })
    return result.applied
  })

  core.register('slides:set-advance-times', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || !Array.isArray(op?.times)) return false
    const times = op.times.flatMap((value) => {
      const entry = asRecord(value)
      return typeof entry?.slideIndex === 'number' &&
        Number.isInteger(entry.slideIndex) &&
        session.opened.deck.slides[entry.slideIndex]
        ? [{ slideIndex: entry.slideIndex, ms: entry.ms }]
        : []
    })
    if (times.length === 0) return false
    const result = runSessionTxn(session, ctx, {
      ops: times.map(({ slideIndex, ms }) => ({
        op: 'setAdvanceTime' as const,
        target: { slide: slideIndex },
        ms,
      })),
    })
    return result.applied
  })

  core.register('slides:save-recording', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || !Array.isArray(op?.slides)) return null
    const recorded = op.slides.flatMap((value) => {
      const slide = asRecord(value)
      return typeof slide?.slideIndex === 'number' &&
        Number.isInteger(slide.slideIndex) &&
        session.opened.deck.slides[slide.slideIndex] &&
        typeof slide.wavBase64 === 'string' &&
        typeof slide.durationMs === 'number' &&
        Number.isFinite(slide.durationMs) &&
        typeof slide.advanceMs === 'number' &&
        Number.isFinite(slide.advanceMs)
        ? [slide]
        : []
    })
    if (recorded.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ops: recorded.flatMap((slide) => [
        {
          op: 'addNarration' as const,
          target: { slide: slide.slideIndex as number },
          bytes: slide.wavBase64 as string,
          ext: 'wav',
          durationMs: slide.durationMs as number,
        },
        {
          op: 'setAdvanceTime' as const,
          target: { slide: slide.slideIndex as number },
          ms: slide.advanceMs as number,
        },
      ]),
    })
    return result.applied ? renderSlides(session) : null
  })

  core.register('slides:clear-narration', (params, ctx) => {
    const session = active(ctx)
    if (!session || !Array.isArray(params)) return null
    const slideIndexes = [...new Set(params)].filter((index): index is number => {
      if (typeof index !== 'number' || !Number.isInteger(index)) return false
      const slide = session.opened.deck.slides[index]
      return Boolean(slide && narrationSpids(slide).length > 0)
    })
    if (slideIndexes.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ops: slideIndexes.map((slide) => ({ op: 'clearNarration' as const, target: { slide } })),
    })
    return result.applied ? renderSlides(session) : null
  })

  core.register('slides:apply-edit-script', (params, ctx) => {
    const session = active(ctx)
    const script = asRecord(params)
    if (
      !session ||
      typeof script?.slideIndex !== 'number' ||
      typeof script.fitWidthPx !== 'number' ||
      !Number.isFinite(script.fitWidthPx) ||
      script.fitWidthPx <= 0 ||
      !Array.isArray(script.boxes) ||
      !Array.isArray(script.edits)
    ) {
      return null
    }
    let ops: ReturnType<typeof mapScriptOps>
    try {
      ops = mapScriptOps(session.opened, script as unknown as Parameters<typeof mapScriptOps>[1])
    } catch (error) {
      return { error: error instanceof Error ? error.message : String(error) }
    }
    if (ops.length === 0) return null
    const plan = runTxn(session.opened, { ops, dryRun: true })
    if (plan.failures?.length) return { error: plan.failures[0]!.error }
    const result = runSessionTxn(session, ctx, { ops })
    if (!result.applied) {
      return { error: result.failures?.[0]?.error ?? 'the transaction could not be applied' }
    }
    const slide = renderSlides(session)[script.slideIndex]
    if (!slide) return null
    const notes = (result.records ?? []).flatMap((record) => {
      const note = asRecord(record.after)?.note
      return typeof note === 'string' ? [`${record.op.target?.el ?? record.op.op}: ${note}`] : []
    })
    return { slide, ...(notes.length ? { notes } : {}) }
  })

  core.register('slides:flip-elements', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Array.isArray(op.sourceIds) ||
      !op.sourceIds.every((id) => typeof id === 'string') ||
      (op.axis !== 'h' && op.axis !== 'v')
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'flipElements',
          target: { slide: op.slideIndex },
          els: op.sourceIds,
          axis: op.axis,
          ...(typeof op.groupId === 'string' ? { group: op.groupId } : {}),
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  const applyTransaction=(ctx:import('@genoffice/api-contract').ApiContext,request:import('@genoffice/api-contract').SlidesTransaction)=>{
    const session=active(ctx)
    if(!session)return {applied:false,failures:[{index:0,error:'No presentation is open.'}]}
    return applySlidesBatch(session,request,{
      renderPage:(deck,index)=>renderPage(deck,index,new Date()),
      renderSlides, resize: applyTextAutofit, metrics:getSlidesFontMetrics,
      canEdit:()=>options.canEdit?.(ctx)!==false,
      onBlocked:()=>ctx.emit?.('slides:read-only-blocked',undefined),
      prepare:()=>{
        const before=takeSnapshot(session)
        return ()=>pushSessionHistory(session,before,ctx,options)
      },
    })
  }
  core.register('slides:apply-txn', (params,ctx)=>applyTransaction(ctx,params))

  core.register('slides:edit-text', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.sourceId !== 'string')
      return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setText',
          target: { slide: op.slideIndex, el: op.sourceId },
          paragraphs: op.paragraphs,
          ...(typeof op.groupId === 'string' ? { group: op.groupId } : {}),
        },
      ],
    })
    if (!result.applied) return null
    session.dirty = true
    return renderSlides(session)[op.slideIndex] ?? null
  })

  core.register('slides:edit-transform', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      options.canEdit?.(ctx) === false ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx)
    ) {
      return null
    }
    const payload = transformPayload(session, op, op.slideIndex, op.fitWidthPx)
    if (!payload) return null
    const txnOp = payload as Parameters<typeof runTxn>[1]['ops'][number]
    const preview = op.preview === true
    const wasPreview = session.transformPreview
    const firstPreview = preview && !wasPreview
    if (firstPreview) {
      const validation = runTxn(session.opened, { dryRun: true, ops: [txnOp] })
      if (validation.failures?.length) return null
      session.previewRedo = session.redoStack
      pushSessionHistory(session, takeSnapshot(session), ctx, options)
      session.transformPreview = true
    }
    const result =
      preview || wasPreview
        ? runTxn(session.opened, { ops: [txnOp] })
        : runSessionTxn(session, ctx, { ops: [txnOp] })
    if (result.failures?.length || (firstPreview && !result.applied)) {
      if (session.transformPreview) {
        cancelTransformPreview(session, ctx, op.slideIndex, options)
      }
      return null
    }
    if (preview) {
      if (result.applied) {
        session.dirty = true
        options.onSessionChanged?.(ctx, session)
      }
      return renderSlides(session)[op.slideIndex] ?? null
    }
    if (wasPreview) {
      session.transformPreview = false
      session.previewRedo = undefined
      session.dirty = true
      notifyHistory(session, ctx, options.onHistoryChanged)
      options.onSessionChanged?.(ctx, session)
      return renderSlides(session)[op.slideIndex] ?? null
    }
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:cancel-transform-preview', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session?.transformPreview) return null
    return cancelTransformPreview(
      session,
      ctx,
      typeof op?.slideIndex === 'number' ? op.slideIndex : 0,
      options,
    )
  })

  core.register('slides:edit-transform-multi', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      !Array.isArray(op.items) ||
      op.items.length === 0
    ) {
      return null
    }
    const payloads = op.items.map((item) => {
      const input = asRecord(item)
      return input
        ? transformPayload(session, input, op.slideIndex as number, op.fitWidthPx as number)
        : null
    })
    if (payloads.some((payload) => payload === null)) return null
    const result = runSessionTxn(session, ctx, {
      ops: payloads as Parameters<typeof runTxn>[1]['ops'],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:batch-edit-transform', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      !Array.isArray(op.items) ||
      op.items.length === 0
    ) {
      return null
    }
    const payloads = op.items.map((item) => {
      const input = asRecord(item)
      return input
        ? transformPayload(session, input, op.slideIndex as number, op.fitWidthPx as number, false)
        : null
    })
    if (payloads.some((payload) => payload === null)) return null
    const result = runSessionTxn(session, ctx, {
      ops: payloads as Parameters<typeof runTxn>[1]['ops'],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:edit-connector-endpoints', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      ![op.x1Px, op.y1Px, op.x2Px, op.y2Px].every(
        (value) => typeof value === 'number' && Number.isFinite(value),
      )
    ) {
      return null
    }
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const toEmu = (value: number) => Math.round((value / scale) * EMU_PER_PX_96)
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setConnectorEndpoints',
          target: { slide: op.slideIndex, el: op.sourceId },
          p1: { x: toEmu(op.x1Px as number), y: toEmu(op.y1Px as number) },
          p2: { x: toEmu(op.x2Px as number), y: toEmu(op.y2Px as number) },
          ...(op.start === undefined ? {} : { start: op.start }),
          ...(op.end === undefined ? {} : { end: op.end }),
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:set-element-font', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Array.isArray(op.sourceIds) ||
      !op.sourceIds.every((id) => typeof id === 'string')
    ) {
      return null
    }
    const fontKeys = [
      'fontFamily',
      'fontSizePt',
      'fontSizeStep',
      'strike',
      'bold',
      'italic',
      'underline',
      'color',
      'colorScheme',
      'cap',
      'letterSpacingPt',
      'kernPt',
      'underlineStyle',
      'underlineColor',
      'strikeStyle',
      'baselinePct',
      'eaFontFamily',
      'lang',
      'noProof',
      'outline',
      'shadow',
      'glow',
      'reflection',
    ]
    const font = copyDefinedFields(op, fontKeys)
    const slideIndex = op.slideIndex as number
    const sourceIds = op.sourceIds as string[]
    const members = Array.isArray(op.members) ? op.members : []
    const ops = [
      ...sourceIds.map((id) => ({
        op: 'setFont',
        target: { slide: slideIndex, el: id },
        font,
        ...(typeof op.groupId === 'string' ? { group: op.groupId } : {}),
        ...(op.cells === undefined ? {} : { cells: op.cells }),
        ...(op.smartArtNode === undefined ? {} : { node: op.smartArtNode }),
      })),
      ...members.flatMap((value) => {
        const member = asRecord(value)
        return typeof member?.sourceId === 'string' && typeof member.groupId === 'string'
          ? [
              {
                op: 'setFont',
                target: { slide: slideIndex, el: member.sourceId },
                font,
                group: member.groupId,
              },
            ]
          : []
      }),
    ]
    if (ops.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ops: ops as Parameters<typeof runTxn>[1]['ops'],
      isolation: 'per_op',
    })
    if (!result.applied) return null
    if (op.indentDelta) materializeSlide(session.opened, slideIndex)
    return renderSlides(session)[slideIndex] ?? null
  })

  core.register('slides:set-element-paragraph-format', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Array.isArray(op.sourceIds) ||
      !op.sourceIds.every((id) => typeof id === 'string')
    ) {
      return null
    }
    const formatKeys = [
      'bullet',
      'bulletChar',
      'bulletFont',
      'numType',
      'startAt',
      'bulletImage',
      'bulletHangEmu',
      'bulletSizePct',
      'bulletColor',
      'lineSpacingPct',
      'lineSpacingPt',
      'marLEmu',
      'indentEmu',
      'spaceBeforePt',
      'spaceAfterPt',
      'align',
      'rtl',
      'indentDelta',
    ]
    const format = copyDefinedFields(op, formatKeys)
    const slideIndex = op.slideIndex as number
    const sourceIds = op.sourceIds as string[]
    const members = Array.isArray(op.members) ? op.members : []
    const ops = [
      ...sourceIds.map((id) => ({
        op: 'setParagraphFormat',
        target: { slide: slideIndex, el: id },
        format,
        ...(typeof op.groupId === 'string' ? { group: op.groupId } : {}),
        ...(op.cells === undefined ? {} : { cells: op.cells }),
      })),
      ...members.flatMap((value) => {
        const member = asRecord(value)
        return typeof member?.sourceId === 'string' && typeof member.groupId === 'string'
          ? [
              {
                op: 'setParagraphFormat',
                target: { slide: slideIndex, el: member.sourceId },
                format,
                group: member.groupId,
              },
            ]
          : []
      }),
    ]
    if (ops.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ops: ops as Parameters<typeof runTxn>[1]['ops'],
      isolation: 'per_op',
    })
    return result.applied ? (renderSlides(session)[slideIndex] ?? null) : null
  })

  core.register('slides:reorder-element', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      !['front', 'back', 'forward', 'backward'].includes(String(op.dir))
    ) {
      return null
    }
    const stableRef = stableElementRef(session.opened.deck.slides[op.slideIndex]!, op.sourceId)
    if (!stableRef) return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'reorderElement',
          target: { slide: op.slideIndex, el: stableRef },
          dir: op.dir as 'front' | 'back' | 'forward' | 'backward',
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:list-objects', (params, ctx) => {
    const session = active(ctx)
    const slideIndex = typeof params === 'number' ? params : -1
    const slide = session?.opened.deck.slides[slideIndex]
    if (!slide) return []

    const rowsOf = (
      rows: GroupMemberRow[],
      models: SlideElement[],
    ): Array<Record<string, unknown>> =>
      [...rows].reverse().map((row) => {
        const model = models.find((child) => String(child.nvId ?? '') === row.nvId)
        return {
          sourceId: model?.id ?? `nv:${row.nvId}`,
          nvId: row.nvId,
          kind: model?.type ?? row.kind,
          name: row.name,
          hidden: row.hidden,
          locked: row.locked,
          ...(row.children
            ? {
                children: rowsOf(
                  row.children,
                  model?.type === 'group' ? (model as GroupElement).children : [],
                ),
              }
            : {}),
        }
      })

    return [...slide.elements].reverse().map((element) => {
      const isGroup =
        element.type === 'group' ||
        (element.type === 'passthrough' && element.anchor.originalXml.startsWith('<p:grpSp'))
      const members = isGroup
        ? rowsOf(
            groupMemberRows(element.anchor.originalXml),
            element.type === 'group' ? (element as GroupElement).children : [],
          )
        : undefined
      const durableId = elementDurableId(element)
      return {
        sourceId: element.id,
        kind: isGroup ? 'group' : element.type,
        ...elementNvProps(element),
        ...(durableId ? { key: durableId } : {}),
        ...(members ? { children: members } : {}),
      }
    })
  })

  core.register('slides:set-objects-hidden', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const elements =
      typeof op?.slideIndex === 'number'
        ? session?.opened.deck.slides[op.slideIndex]?.elements
        : undefined
    if (
      !session ||
      !elements ||
      typeof op?.hidden !== 'boolean' ||
      !Array.isArray(op.sourceIds) ||
      !op.sourceIds.every((id) => typeof id === 'string')
    ) {
      return null
    }
    const ops = [...new Set(op.sourceIds as string[])].flatMap((sourceId) => {
      const element = elements.find((candidate) => matchesElementRef(candidate, sourceId))
      if (!element || elementNvProps(element).hidden === op.hidden) return []
      return [
        {
          op: 'setElementHidden' as const,
          target: { slide: op.slideIndex as number, el: elementDurableId(element) ?? element.id },
          hidden: op.hidden as boolean,
        },
      ]
    })
    if (ops.length === 0) return null
    const result = runSessionTxn(session, ctx, { ops })
    return result.applied ? (renderSlides(session)[op.slideIndex as number] ?? null) : null
  })

  core.register('slides:get-alt-text', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const slide = session?.opened.deck.slides[op?.slideIndex as number]
    const sourceId = op?.sourceId
    if (!slide || typeof sourceId !== 'string') return ''
    const element = slide.elements.find((candidate) => matchesElementRef(candidate, sourceId))
    return element ? elementAltText(element) : ''
  })

  core.register('slides:set-alt-text', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const slide = session?.opened.deck.slides[op?.slideIndex as number]
    if (
      !session ||
      !slide ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.text !== 'string'
    ) {
      return null
    }
    const stableRef = stableElementRef(slide, op.sourceId)
    if (!stableRef) return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setElementAltText',
          target: { slide: op.slideIndex, el: stableRef },
          text: op.text,
        },
      ],
    })
    if (!result.applied) return null
    const updated = session.opened.deck.slides[op.slideIndex]?.elements.find((element) =>
      matchesElementRef(element, stableRef),
    )
    return {
      slide: renderSlides(session)[op.slideIndex] ?? null,
      sourceId: updated?.id ?? op.sourceId,
    }
  })

  core.register('slides:change-shape', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.prst !== 'string'
    ) {
      return null
    }
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setShapeGeometry',
          target: { slide: op.slideIndex, el: op.sourceId },
          prst: op.prst,
          ...(typeof op.groupId === 'string' && op.groupId ? { group: op.groupId } : {}),
        },
      ],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:set-shape-adjust', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const adjust = asRecord(op?.adjust)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      !adjust
    ) {
      return null
    }
    return previewableSlideEdit(
      session,
      ctx,
      op.slideIndex,
      {
        op: 'setShapeAdjust',
        target: { slide: op.slideIndex, el: op.sourceId },
        adjust,
        ...(typeof op.groupId === 'string' && op.groupId ? { group: op.groupId } : {}),
      },
      op.preview === true,
    )
  })

  core.register('slides:set-shape-geometry', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const path = asRecord(op?.pathPx)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.fitWidthPx !== 'number' ||
      !Number.isFinite(op.fitWidthPx) ||
      op.fitWidthPx <= 0 ||
      typeof path?.w !== 'number' ||
      !Number.isFinite(path.w) ||
      typeof path.h !== 'number' ||
      !Number.isFinite(path.h) ||
      !Array.isArray(path.cmds) ||
      !path.cmds.every((value) => {
        const command = asRecord(value)
        return (
          typeof command?.op === 'string' &&
          Array.isArray(command.pts) &&
          command.pts.every((point) => typeof point === 'number' && Number.isFinite(point))
        )
      })
    ) {
      return null
    }
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    if (!Number.isFinite(scale) || scale <= 0) return null
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const pathEmu = {
      w: toEmu(path.w),
      h: toEmu(path.h),
      cmds: path.cmds.map((value) => {
        const command = asRecord(value)!
        return { op: command.op, pts: (command.pts as number[]).map(toEmu) }
      }),
    }
    return previewableSlideEdit(
      session,
      ctx,
      op.slideIndex,
      {
        op: 'setShapeCustomGeometry',
        target: { slide: op.slideIndex, el: op.sourceId },
        path: pathEmu,
        ...(typeof op.groupId === 'string' && op.groupId ? { group: op.groupId } : {}),
      },
      op.preview === true,
    )
  })

  core.register('slides:set-text-anchor', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (!session || typeof op?.slideIndex !== 'number' || typeof op.anchor !== 'string') {
      return null
    }
    const sourceIds = Array.isArray(op.sourceIds) ? op.sourceIds : [op.sourceId]
    const members = Array.isArray(op.members) ? op.members : []
    const txnOps = [
      ...sourceIds.flatMap((sourceId) =>
        typeof sourceId === 'string'
          ? [
              {
                op: 'setTextAnchor' as const,
                target: { slide: op.slideIndex as number, el: sourceId },
                anchor: op.anchor as string,
              },
            ]
          : [],
      ),
      ...members.flatMap((value) => {
        const member = asRecord(value)
        return typeof member?.sourceId === 'string' && typeof member.groupId === 'string'
          ? [
              {
                op: 'setTextAnchor' as const,
                target: { slide: op.slideIndex as number, el: member.sourceId },
                anchor: op.anchor as string,
                group: member.groupId,
              },
            ]
          : []
      }),
    ]
    if (txnOps.length === 0) return null
    const result = runSessionTxn(session, ctx, {
      ops: txnOps as Parameters<typeof runTxn>[1]['ops'],
    })
    return result.applied ? (renderSlides(session)[op.slideIndex] ?? null) : null
  })

  core.register('slides:rename-object', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const slide = session?.opened.deck.slides[op?.slideIndex as number]
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.name !== 'string' ||
      !slide
    ) {
      return null
    }
    const stableRef = stableElementRef(slide, op.sourceId)
    if (!stableRef) return null
    const result = runSessionTxn(session, ctx, {
      ops: [
        {
          op: 'setElementName',
          target: { slide: op.slideIndex, el: stableRef },
          name: op.name,
        },
      ],
    })
    if (!result.applied) return null
    const updated = session.opened.deck.slides[op.slideIndex]?.elements.find((element) =>
      matchesElementRef(element, stableRef),
    )
    return {
      slide: renderSlides(session)[op.slideIndex] ?? null,
      sourceId: updated?.id ?? op.sourceId,
    }
  })

  core.register('slides:set-objects-locked', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const elements =
      typeof op?.slideIndex === 'number'
        ? session?.opened.deck.slides[op.slideIndex]?.elements
        : undefined
    if (
      !session ||
      !elements ||
      typeof op?.locked !== 'boolean' ||
      !Array.isArray(op.sourceIds) ||
      !op.sourceIds.every((id) => typeof id === 'string')
    ) {
      return null
    }
    const aspect = op.aspect === true
    const ops = [...new Set(op.sourceIds as string[])].flatMap((sourceId) => {
      const element = elements.find((candidate) => matchesElementRef(candidate, sourceId))
      if (!element) return []
      const alreadyLocked = aspect
        ? isAspectLockedXml(element.anchor.originalXml)
        : elementNvProps(element).locked
      if (alreadyLocked === op.locked) return []
      return [
        {
          op: aspect ? ('setElementAspectLock' as const) : ('setElementLocked' as const),
          target: { slide: op.slideIndex as number, el: elementDurableId(element) ?? element.id },
          locked: op.locked as boolean,
        },
      ]
    })
    if (ops.length === 0) return null
    const result = runSessionTxn(session, ctx, { ops })
    return result.applied ? (renderSlides(session)[op.slideIndex as number] ?? null) : null
  })

  const slideOrderOps = (
    slideIndex: number,
    from: readonly string[],
    to: readonly string[],
    stableRefs: ReadonlyMap<string, string>,
  ): Parameters<typeof runTxn>[1]['ops'] => {
    const order = [...from]
    const ops: Parameters<typeof runTxn>[1]['ops'] = []
    to.forEach((id, targetIndex) => {
      const currentIndex = order.indexOf(id)
      for (let index = currentIndex; index > targetIndex; index -= 1) {
        ops.push({
          op: 'reorderElement',
          target: { slide: slideIndex, el: stableRefs.get(id) ?? id },
          dir: 'backward',
        })
      }
      order.splice(currentIndex, 1)
      order.splice(targetIndex, 0, id)
    })
    return ops
  }

  const reorderSlideObjects = (
    session: SlidesSession,
    context: import('@genoffice/api-contract').ApiContext,
    slideIndex: number,
    targetOrder: string[],
  ): unknown | null => {
    const elements = session.opened.deck.slides[slideIndex]?.elements
    if (!elements) return null
    const currentOrder = elements.map((element) => element.id)
    if (
      targetOrder.length !== currentOrder.length ||
      new Set(targetOrder).size !== currentOrder.length ||
      !currentOrder.every((id) => targetOrder.includes(id))
    ) {
      return null
    }
    const stableRefs = new Map(
      elements.map((element) => [element.id, elementDurableId(element) ?? element.id]),
    )
    const ops = slideOrderOps(slideIndex, currentOrder, targetOrder, stableRefs)
    if (ops.length === 0) return null
    const result = runSessionTxn(session, context, { ops })
    return result.applied ? (renderSlides(session)[slideIndex] ?? null) : null
  }

  core.register('slides:set-object-order', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      !Array.isArray(op.sourceIds) ||
      !op.sourceIds.every((id) => typeof id === 'string')
    ) {
      return null
    }
    return reorderSlideObjects(session, ctx, op.slideIndex, op.sourceIds as string[])
  })

  core.register('slides:move-object', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.sourceId !== 'string' ||
      typeof op.toIndex !== 'number' ||
      !Number.isInteger(op.toIndex)
    ) {
      return null
    }
    const elements = session.opened.deck.slides[op.slideIndex]?.elements
    if (!elements || !elements.some((element) => element.id === op.sourceId)) return null
    const targetOrder = elements.map((element) => element.id).filter((id) => id !== op.sourceId)
    targetOrder.splice(Math.max(0, Math.min(targetOrder.length, op.toIndex)), 0, op.sourceId)
    return reorderSlideObjects(session, ctx, op.slideIndex, targetOrder)
  })

  core.register('slides:edit-group-member', (params, ctx) => {
    const session = active(ctx)
    const op = asRecord(params)
    const edit = asRecord(op?.edit)
    if (
      !session ||
      typeof op?.slideIndex !== 'number' ||
      typeof op.groupId !== 'string' ||
      !Array.isArray(op.members) ||
      !op.members.length ||
      !op.members.every((member) => typeof member === 'string') ||
      !edit
    ) {
      return null
    }
    const slide = session.opened.deck.slides[op.slideIndex]
    const top = slide?.elements.find((element) => matchesElementRef(element, op.groupId as string))
    if (!slide || top?.type !== 'group') return null

    const mutation =
      typeof edit.name === 'string'
        ? { op: 'setElementName', name: edit.name }
        : typeof edit.hidden === 'boolean'
          ? { op: 'setElementHidden', hidden: edit.hidden }
          : typeof edit.locked === 'boolean'
            ? { op: 'setElementLocked', locked: edit.locked }
            : typeof edit.to === 'number' && Number.isInteger(edit.to)
              ? { op: 'reorderElement', to: edit.to }
              : null
    if (!mutation) return null

    const groupId = elementDurableId(top) ?? op.groupId
    const ops = (op.members as string[]).map((member) => ({
      ...mutation,
      target: {
        slide: op.slideIndex as number,
        el: resolveGroupChildId(slide, groupId, member),
      },
      group: groupId,
    }))
    const result = runSessionTxn(session, ctx, {
      ops: ops as Parameters<typeof runTxn>[1]['ops'],
    })
    if (!result.applied) return null
    const groupAfter = session.opened.deck.slides[op.slideIndex]?.elements.find((element) =>
      matchesElementRef(element, groupId),
    )
    return groupAfter
      ? { slide: renderSlides(session)[op.slideIndex] ?? null, groupId: groupAfter.id }
      : null
  })

  async function persistDeck(session:SlidesSession,path:string,ctx:import('@genoffice/api-contract').ApiContext){
    const previousPath=session.path
      await writeDeckFile(session, path)
      session.path = path
      await recovery.discard(session, previousPath)
      const finalPath = await notifyFileOpened(ctx, path)
      session.path = finalPath
      recordRecent(finalPath)
      await options.onSaved?.(ctx, finalPath, previousPath)
      options.onSessionChanged?.(ctx, session)
    return finalPath
  }

  async function saveForAutomation(ctx:import('@genoffice/api-contract').ApiContext,filePath:string,overwrite:boolean){
    const session=active(ctx)
    if(!session)throw new Error('The presentation is closed.')
    if(session.readOnly||options.canEdit?.(ctx)===false)throw new Error('The presentation is read-only.')
    const path=slidesAutomationPath(filePath,overwrite)
    return {path:await persistDeck(session,path,ctx)}
  }

  core.register('slides:save', async (_params, ctx) => {
    const session = active(ctx)
    if (!session) return { ok: false, error: 'no presentation open' }
    if (session.readOnly || options.canEdit?.(ctx) === false) return { ok: false, error: 'The presentation is read-only.' }
    let path = session.path
    if (!path) {
      path =
        options.untitledSavePath?.(ctx) ??
        options.uniquePath(core.paths.newFileFolder(ctx) ?? options.defaultSaveDir(), tm('untitledDeck') + '.pptx')
    }
    try {
      const finalPath=await persistDeck(session,path,ctx)
      return { ok: true, path: finalPath, slides: renderSlides(session) }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('slides:save-as', async (params, ctx) => {
    const session = active(ctx)
    if (!session || (!options.saveAsPath && !ctx.dialog)) return { ok: false }
    const name = typeof params === 'string' && params ? params : 'Presentation.pptx'
    const folder = session.path ? dirname(session.path) : core.paths.newFileFolder(ctx)
    const defaultPath = join(folder ?? options.defaultSaveDir(), name)
    let selectedPath: string | null
    if (options.saveAsPath) {
      selectedPath = await options.saveAsPath(ctx, folder || ctx.transport === 'web' ? defaultPath : name)
    } else {
      const selection = await ctx.dialog!.showSaveDialog({
        defaultPath,
        filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
      })
      selectedPath = selection.canceled ? null : (selection.filePath ?? null)
    }
    if (!selectedPath || ctx.signal?.aborted || active(ctx) !== session) return { ok: false }
    const path = extname(selectedPath) ? selectedPath : selectedPath + '.pptx'
    try {
      const finalPath=await persistDeck(session,path,ctx)
      return { ok: true, path: finalPath, slides: renderSlides(session) }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  const templatesDir = () => join(options.userDataDir ?? options.defaultSaveDir(), 'Templates')
  const templateExtension = /\.(potx|pptx)$/i
  const maxGalleryTemplates = 60
  const maxTemplateThumbnailBytes = 2 * 1024 * 1024

  core.register('slides:list-templates', async () => {
    const dir = templatesDir()
    await mkdir(dir, { recursive: true })
    const names = (await readdir(dir))
      .filter(
        (name) => templateExtension.test(name) && !name.startsWith('.') && !name.startsWith('~$'),
      )
      .sort((left, right) => left.localeCompare(right))
      .slice(0, maxGalleryTemplates)
    const entries: Array<{ name: string; thumbnail?: string }> = []
    for (const name of names) {
      try {
        const picture = await readPackageThumbnail(await readFile(join(dir, name)))
        entries.push(
          picture && picture.data.length <= maxTemplateThumbnailBytes
            ? {
                name,
                thumbnail: `data:${picture.mime};base64,${Buffer.from(picture.data).toString('base64')}`,
              }
            : { name },
        )
      } catch {
        entries.push({ name })
      }
    }
    return entries
  })

  core.register('slides:save-as-template', async (params, ctx) => {
    const session = active(ctx)
    if (!session || !ctx.dialog) return { ok: false, error: 'no file open' }
    const values = Array.isArray(params) ? params : [params]
    const requestedName = typeof values[0] === 'string' ? values[0].trim() : ''
    const defaultName = requestedName || 'Presentation'
    const dir = templatesDir()
    await mkdir(dir, { recursive: true })
    const selection = await ctx.dialog.showSaveDialog({
      title: 'Save as template',
      defaultPath: join(dir, `${defaultName}.potx`),
      filters: [{ name: 'PowerPoint Template', extensions: ['potx'] }],
    })
    if (selection.canceled || !selection.filePath) return { ok: false }
    const path = extname(selection.filePath) ? selection.filePath : `${selection.filePath}.potx`
    const tempPath = `${path}.${randomUUID()}.tmp`
    try {
      await saveTemplateToFile(session.opened, tempPath)
      await rename(tempPath, path)
      return { ok: true, path }
    } catch (error) {
      await unlink(tempPath).catch(() => {})
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('slides:new-from-template', async (params, ctx) => {
    const values = Array.isArray(params) ? params : [params]
    const requestedWidth = values[0]
    const fitWidthPx =
      typeof requestedWidth === 'number' && Number.isFinite(requestedWidth) && requestedWidth > 0
        ? requestedWidth
        : 1280
    const dir = templatesDir()
    await mkdir(dir, { recursive: true })
    let filePath: string
    if (values[1] !== undefined) {
      const name = String(values[1])
      if (name !== basename(name) || !templateExtension.test(name)) return null
      filePath = join(dir, name)
      const info = await stat(filePath).catch(() => null)
      if (!info?.isFile()) return null
    } else {
      const selection = await ctx.dialog?.showOpenDialog({
        title: 'Open presentation template',
        defaultPath: dir,
        properties: ['openFile'],
        filters: [{ name: 'PowerPoint Template', extensions: ['potx'] }],
      })
      if (!selection || selection.canceled || !selection.filePaths[0]) return null
      filePath = selection.filePaths[0]
    }
    const opened = await openPptx(await readFile(filePath))
    setPackageKind(opened.archive, 'presentation')
    const state = rendererState(ctx)
    const session: SlidesSession = {
      path: '',
      opened,
      fitWidthPx,
      dirty: false,
      undoStack: [],
      redoStack: [],
    }
    state.session = session
    state.pendingPath = null
    options.onSessionOpened?.(ctx, session)
    return openResult(session)
  })

  // Each deck may be attached to several editor or presenter windows.
  const snapshot = async () => {
    const sessions = new Set(options.openSessions?.() ?? [])
    for (const state of renderers.values()) if (state.session) sessions.add(state.session)
    for (const session of sessions) {
      if (sessionDirty(session) && !session.readOnly) await recovery.snapshot(session)
    }
  }
  const timer = setInterval(() => void snapshot(), 30_000)
  timer.unref?.()
  return {
    recovery,
    activePath(ctx: import('@genoffice/api-contract').ApiContext): string | undefined {
      const key = rendererStateKey(ctx)
      if (key === null) return undefined
      const session = options.getSession?.(ctx)
      return (session === undefined ? renderers.get(key)?.session : session)?.path
    },
    applyTransaction,saveForAutomation,
    snapshot,
    async close() {
      clearInterval(timer)
      for (const {owner} of videoFiles.values()) await closeVideoFilesFor(owner, true)
      renderers.clear()
      rendererContexts.clear()
    },
  }
}
