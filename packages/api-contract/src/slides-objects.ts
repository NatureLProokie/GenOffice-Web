export interface ActionFileLabels {
  ask: string
  warn: string
  open: string
  cancel: string
  missing: string
  blocked: string
}

export interface InsertObjectOp {
  slideIndex: number
  token?: string
  create?: 'docx' | 'xlsx' | 'pptx'
  displayAsIcon?: boolean
  iconBase64: string
  wPx: number
  hPx: number
  fitWidthPx: number
}

export interface LinkedDeckRef {
  target: string
  slideId?: number
  slide?: number
}

export interface LinkedDeck {
  slides: unknown[]
  startAt: number
  customShows: unknown[]
  notes: Array<{ text: string; equations: unknown[] }>
  canKeepInk: boolean
}

export interface ShowInkOp {
  fitWidthPx: number
  slides: Array<{
    slideIndex: number
    ink: {
      base64: string
      strokes: Array<{
        points: number[]
        color: string
        tool: 'pen' | 'highlighter'
        brush?: unknown
      }>
    }
  }>
}
