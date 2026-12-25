import type {SlidesTransaction,SlidesTransactionResult} from '@genoffice/api-contract'
import {matchesElementRef, materializeSlide, patchBodyPrAutofit, slideDurableId, type Slide, type TextElement} from '@genoffice/pptx-engine'
import {runTxn, type OpRecord} from '@genoffice/pptx-ops'
import {layoutText,makeViewport, type RenderSlide,type FontMetricsProvider} from '@genoffice/pptx-render'
import type {SlidesSession as Session} from './slides-runtime-service'
import {journalOps, markMetaDirty} from './slides-journal'

interface BatchHost {
  renderPage:(session:Session,index:number)=>RenderSlide
  renderSlides:(session:Session)=>RenderSlide[]
  resize:(session:Session,index:number,id:string,rendered:RenderSlide|undefined)=>RenderSlide|null
  metrics:()=>FontMetricsProvider
  canEdit:()=>boolean
  onBlocked:()=>void
  prepare:()=>()=>void
}
function findEl(slide: Slide, sourceId: string): TextElement | undefined {
  const el = slide.elements.find((e) => matchesElementRef(e, sourceId))
  if (el && (el.type === 'text' || el.type === 'shape')) return el as TextElement
  return undefined
}

const READ_ONLY_ERROR =
  'The presentation is open read-only. Nothing was changed; the reader has to choose Edit Anyway first.'

/** Shared by renderer RPC and the shell automation bridge. Only commit a snapshot after a successful run. */
export function applySlidesBatch(session:Session,req:SlidesTransaction,host:BatchHost):SlidesTransactionResult<RenderSlide> {
  const ops = Array.isArray(req?.ops) ? (req.ops as Parameters<typeof runTxn>[1]['ops']) : []
  if (ops.length === 0 || ops.length > 50) {
    return {
      applied: false,
      failures: [
        { index: 0, error: 'ops must be a non-empty array (at most 50 per transaction).' },
      ],
    }
  }
  const isolation = req.isolation === 'per_op' ? ('per_op' as const) : ('atomic' as const)
  const compact = (fails?: Array<{ index: number; error: string }>) =>
    fails?.map((f) => ({ index: f.index, error: f.error }))
  if (req.dryRun===true) {
    const r = runTxn(session.opened, { ops, isolation, dryRun: true })
    return {
      applied: false,
      dryRun: true,
      plan: r.plan ?? [],
      ...(r.failures?.length ? { failures: compact(r.failures) } : {}),
    }
  }
  if(session.readOnly || !host.canEdit()){
    host.onBlocked()
    return {applied:false, failures:ops.map((_,index)=>({index,error:READ_ONLY_ERROR}))}
  }
  const commit=host.prepare()
  const r=runTxn(session.opened,{ops,isolation})
  if(!r.applied)return {applied:false,failures:compact(r.failures)}
  journalOps(session,'batch',r.records??[])
  session.dirty=true
  // Some ops change only package state (setNotes, a theme commit) and leave no
  // element dirty, so without this the session would still look clean and a
  // close could discard the edit. Element-level ops set their own flags; this
  // covers the archive-only ones.
  markMetaDirty(session)
  // Post-pass mirroring the dedicated shims (autofit/reparse are render concerns and live
  // outside the executor): text ops get autofit resize + fontScale write-back, level changes
  // materialize, and XML-patching ops reparse the page so the final render reflects them.
  // Slides are re-found by the executor-stamped durable id: a numeric target.slide drifts
  // when a later structural op (deleteSlide/moveSlide/duplicateSlide) shifts pages.
  const slideIdxOf = (rec: OpRecord): number => {
    if (rec.slideId)
      return session.opened.deck.slides.findIndex((s) => slideDurableId(s) === rec.slideId)
    return -1
  }
  const renderedByIdx = new Map<number, RenderSlide | null>()
  for (const rec of r.records ?? []) {
    const o = rec.op
    const idx = slideIdxOf(rec)
    if (idx < 0) continue
    if (o.op === 'setTableStyle' || o.op === 'setChart') {
      materializeSlide(session.opened, idx)
      renderedByIdx.delete(idx)
      continue
    }
    const id = o.target?.el
    if (!id || o.group) continue
    if (o.op !== 'setText' && o.op !== 'setFont' && o.op !== 'setParagraphFormat') continue
    if (o.op === 'setText' && (rec.after as { levelDirty?: boolean } | undefined)?.levelDirty)
      continue
    if (
      o.op === 'setParagraphFormat' &&
      (o.format as { indentDelta?: number } | undefined)?.indentDelta
    ) {
      materializeSlide(session.opened, idx)
      renderedByIdx.delete(idx)
      continue
    }
    let rendered:RenderSlide|null = renderedByIdx.has(idx) ? renderedByIdx.get(idx)! : host.renderPage(session, idx)
    rendered = host.resize(session, idx, id, rendered??undefined)
    rendered = syncAutofitScale(session, idx, id, rendered,host)
    renderedByIdx.set(idx, rendered)
  }
  commit()
  return {
    applied: true,
    records: (r.records ?? []).map((rec) => ({
      op: rec.op.op,
      ...(rec.op.target
        ? { target: `${rec.op.target.slide}${rec.op.target.el ? `/${rec.op.target.el}` : ''}` }
        : {}),
      ...(rec.created ? { created: rec.created } : {}),
      ...(opNote(rec) ? { note: opNote(rec) } : {}),
    })),
    ...(r.failures?.length ? { failures: compact(r.failures) } : {}),
    slides: host.renderSlides(session),
  }
}

/**
 * normAutofit fontScale write-back: when the shrink ratio the layout actually used after a text
 * edit (≤ the stored cap, shrink-only) differs from the stored model value, sync the model and
 * patch the bodyPr attribute — only then does PowerPoint show the same size on open.
 * Triggered only by text edits (resize gestures do not write: the layout cap locks the stored
 * value, and writing back during a gesture would ratchet one way); top-level elements only.
 */
const opNote = (rec: { after?: unknown }) => (rec.after as { note?: string } | undefined)?.note

function syncAutofitScale(
  session: Session,
  slideIndex: number,
  sourceId: string,
  rendered: RenderSlide | null,
  host:BatchHost,
): RenderSlide | null {
  if (!rendered) return rendered
  const slide = session.opened.deck.slides[slideIndex]
  const el = slide ? findEl(slide, sourceId) : undefined
  if (!el?.text || el.text.autofit !== 'shrink') return rendered
  const node = rendered.nodes.find((n) => n.sourceId === el.id)
  if (!node || (node.type !== 'shape' && node.type !== 'text') || !node.text) return rendered
  // The plain render honors the stored fontScale as-is (PowerPoint-on-open semantics);
  // after a text edit, re-run the layout with the autofit ladder enabled to find the
  // ratio PowerPoint would now use (still capped at the stored value).
  const refit = layoutText({
    body: el.text,
    boxWidthPx: node.box.w,
    boxHeightPx: node.box.h,
    metrics: host.metrics(),
    vp: makeViewport(session.opened.deck.size, session.fitWidthPx),
    refitAutofit: true,
  })
  const effective = refit.fontScale
  const effectiveRed = refit.lnSpcReduction ?? 0
  if (
    Math.abs(effective - (el.text.fontScale ?? 1)) < 0.005 &&
    Math.abs(effectiveRed - (el.text.lnSpcReduction ?? 0)) < 0.005
  )
    return rendered
  el.text.fontScale = effective
  if (effectiveRed) el.text.lnSpcReduction = effectiveRed
  else delete el.text.lnSpcReduction
  el.anchor.originalXml = patchBodyPrAutofit(el.anchor.originalXml, effective, effectiveRed)
  slide!.structureDirty = true
  // The render above used the pre-edit stored scale; redo it at the written-back value
  return host.renderPage(session, slideIndex)
}
