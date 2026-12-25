import type { AnimPresetKind } from '@genoffice/pptx-engine/anim-presets'

/** Reveal direction for the directional effects. 'bottom' reveals upward (default); the corners are fly only. */
export type AnimDirection =
  'top' | 'bottom' | 'left' | 'right' | 'topLeft' | 'topRight' | 'bottomLeft' | 'bottomRight'

export type AnimEffectKind =
  | 'appear'
  | 'fade'
  | 'flyIn'
  | 'wipe'
  /** Write-compatible alias for wipe with direction 'top' (the same preset subtype). */
  | 'wipeDown'
  | 'splitIn'
  | 'bounce'
  | 'flipIn'
  | 'zoom' // entrance
  | 'pulse'
  | 'spin'
  | 'grow'
  | 'teeter' // emphasis
  | 'disappear'
  | 'fadeOut'
  | 'flyOut'
  | 'wipeOut'
  | 'shrink'
  | 'zoomOut' // exit
  | 'motionPath' // motion path (move along a path)
  | 'mediaPlay'
  | 'mediaPause'
  | 'mediaStop' // media commands on a video/audio shape
  // the rest of PowerPoint's galleries, each written and played from its own behaviours
  | AnimPresetKind

export type AnimTrigger = 'onClick' | 'withPrev' | 'afterPrev'

/** One animation (list order = play order); sourceId locates the target element. */
export interface AnimationItem<Line = unknown> {
  sourceId: string
  /** the target is a member of this top-level group, at any depth (`sourceId` is the member's id) */
  groupId?: string
  /**
   * The effect plays on these shapes of the diagram `sourceId` is, not on the whole of it
   * (filled by the backend from the kept effect; none for a part with no shape)
   */
  partIds?: string[]
  /** The sound the effect plays as it starts: its relationship id on the slide (filled by the backend) */
  sound?: string
  /** Target element display name (shown in the animation pane, filled by the backend) */
  targetName: string
  effect: AnimEffectKind
  trigger: AnimTrigger
  durationMs: number
  delayMs: number
  /** Path when effect='motionPath' (SVG subset M/L/C/Z, coordinates 0..1 relative to slide width/height) */
  motionPath?: string
  /** PowerPoint's preset path the effect is (its presetID), while motionPath is still that preset's */
  pathPreset?: number
  /** Effect Options > Origin > Locked: the path stays where it is on the slide when its object moves */
  pathLocked?: boolean
  /** Wipe/fly direction (enters only when the engine models one); the player reads it
   *  so a top wipe does not play bottom-up. Defaults per effect when absent. */
  direction?: AnimDirection
  /** Effect Options off their default, as the engine names them ('vertical', 'out+box') */
  variant?: string
  /** Per-paragraph animation: 0-based paragraph number; default = the whole shape */
  paragraph?: number
  /** Trigger > On Click of: the object whose click plays the effect, outside the slide's own order */
  triggerId?: string
  /** the top-level group that object is a member of */
  triggerGroupId?: string
  /** that object's name (filled by the backend) */
  triggerName?: string
  /**
   * The effect's own XML, for one the file wrote differently from what `effect` writes:
   * it is saved back as it came and played from its behaviours. Whatever changes the
   * effect itself (another target, length, direction, paragraph) drops it.
   */
  presetXml?: string
  /** The theme colours an effect that names one plays with (slot -> RRGGBB) */
  schemeColors?: Record<string, string>
  /** Letters or words of the target's text, for an effect built by letter or by word (filled by the backend) */
  buildUnits?: number
  /** Intervals from the first piece's start to the last one's, when not one per piece (filled by the backend) */
  buildSteps?: number
  /** The target of a built effect draws a fill or a line of its own (filled by the backend) */
  buildBody?: boolean
  /** The target's text laid out in the font styles the effect passes through (filled by the backend) */
  textVariants?: AnimTextVariant<Line>[]
}

/** A text laid out again with a font style an effect gives it: the lines as they then break. */
export interface AnimTextVariant<Line = unknown> {
  bold?: boolean
  italic?: boolean
  font?: string
  /** The font size as a multiple of the text's own */
  size: number
  lines: Line[]
}

/** Element pairing key for Morph transitions: cNvPr id / name are stable across pages; sourceId is per-page temporary. */
export interface ShapeKey {
  sourceId: string
  spid: number | null
  name: string
}

/** Overwrite-set the whole page's animation list (add/remove/reorder/param changes all use this). */
export interface SetAnimationsOp<Line = unknown> {
  slideIndex: number
  items: Array<Omit<AnimationItem<Line>, 'targetName' | 'triggerName'>>
}
