export interface SlidesPrivateFontFace {
  id: string
  family: string
  bold: boolean
  italic: boolean
}

export interface SlidesFontCatalogEntry {
  readonly family: string
  readonly script: 'latin' | 'ja' | 'ko' | 'sc' | 'tc'
  readonly license: 'OFL-1.1' | 'Apache-2.0' | 'MIT'
  readonly installed: boolean
  readonly bytes: number
}
