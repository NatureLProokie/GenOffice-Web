import type { AnimationItem as SlideAnimationItem } from '@genoffice/api-contract'
import { animEffectSound, getSlideAnimations, type AnimTarget, type Slide, type SlideAnimation } from '@genoffice/pptx-engine'
import { animSchemeColors, parProgram, presetProgram } from '@genoffice/pptx-engine/anim-behaviors'
import type { RenderSlide, TextLine } from '@genoffice/pptx-render'
import { tm } from './slides-messages'
import { animRefs, diagramPartOf } from './slides-anim-targets'
import { animBuildOf, animTextStyles, animTextVariants } from './slides-anim-text'

type AnimationItem = SlideAnimationItem<TextLine>

const animColorsOf = (
  a: SlideAnimation,
  scheme: Record<string, string> | undefined,
): Pick<AnimationItem, 'schemeColors'> => {
  const program = (a.presetXml && parProgram(a.presetXml)) || presetProgram(a.effect, a.variant)
  const schemeColors = program && scheme ? animSchemeColors(program, scheme) : undefined
  return schemeColors ? { schemeColors } : {}
}

/** Bind OOXML shape ids to the current render tree before exposing playback or edit targets. */
export function slideAnimationItems(
  slide: Slide,
  scheme: Record<string, string> | undefined,
  render: (slide: Slide) => RenderSlide,
): AnimationItem[] {

  const typeLabel: Record<string, string> = {
    text: tm('labelTextBox'),
    shape: tm('labelShape'),
    picture: tm('labelPicture'),
    group: tm('labelGroup'),
    table: tm('labelTable'),
    chart: tm('labelChart'),
    passthrough: tm('labelObject'),
  }
  const out: AnimationItem[] = []
  const animTextOf = (
    a: SlideAnimation,
    { el, groups }: AnimTarget,
  ): Pick<AnimationItem, 'buildUnits' | 'buildSteps' | 'buildBody' | 'textVariants'> => {
    const program = (a.presetXml && parProgram(a.presetXml)) || presetProgram(a.effect, a.variant)
    if (!program) return {}
    const top = groups[0]
    const build = program.build
      ? animBuildOf(slide, el, a.paragraph, program.build.unit, render, top)
      : undefined
    const variants = animTextVariants(
      slide,
      el,
      a.paragraph,
      animTextStyles(program),
      render,
      top,
    )
    return {
      ...(build &&
      (build.units > 1 || (build.units === 1 && (build.body || program.build!.stepMs === 0)))
        ? {
            buildUnits: build.units,
            ...(build.steps !== build.units - 1 ? { buildSteps: build.steps } : {}),
            ...(build.body ? { buildBody: true } : {}),
          }
        : {}),
      ...(variants.length ? { textVariants: variants } : {}),
    }
  }
  const refOf = animRefs(slide, (el) => el.name || typeLabel[el.type] || tm('labelObject'))
  for (const a of getSlideAnimations(slide)) {
    const ref = refOf(a.spid)
    if (!ref) continue // Leftover animations whose target shape was deleted are not echoed back
    const by = a.triggerSpid != null ? refOf(a.triggerSpid) : undefined
    // nothing can start an effect whose trigger shape is gone
    if (a.triggerSpid != null && !by) continue
    const part = ref.target && diagramPartOf(ref.target.el, a.presetXml)
    const sound = animEffectSound(a.presetXml)
    const name = ref.name || tm('labelObject')
    out.push({
      sourceId: ref.id,
      ...(ref.groupId ? { groupId: ref.groupId } : {}),
      ...(part ? { partIds: part.ids } : {}),
      ...(sound ? { sound } : {}),
      targetName: part?.text ? `${name}: ${part.text}` : name,
      effect: a.effect,
      trigger: a.trigger,
      durationMs: a.durationMs,
      delayMs: a.delayMs,
      // a modelled directional effect carries its own direction; a top wipe must not
      // come back to the player as a bare 'wipe' and play bottom-up
      ...(a.direction != null ? { direction: a.direction } : {}),
      ...(a.variant ? { variant: a.variant } : {}),
      ...(a.motionPath != null ? { motionPath: a.motionPath } : {}),
      ...(a.pathPreset != null ? { pathPreset: a.pathPreset } : {}),
      ...(a.pathLocked ? { pathLocked: true } : {}),
      ...(a.paragraph != null ? { paragraph: a.paragraph } : {}),
      ...(a.presetXml != null ? { presetXml: a.presetXml } : {}),
      ...animColorsOf(a, scheme),
      ...(ref.target ? animTextOf(a, ref.target) : {}),
      ...(by
        ? {
            triggerId: by.id,
            ...(by.groupId ? { triggerGroupId: by.groupId } : {}),
            triggerName: by.name || tm('labelObject'),
          }
        : {}),
    })
  }
  return out
}
