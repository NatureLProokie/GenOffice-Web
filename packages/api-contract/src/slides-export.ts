export interface SlidesPdfLink {
  x: number
  y: number
  w: number
  h: number
  href: string
}

export type SlidesPdfPage = { svg: string } | { png: string }

export interface SlidesPdfExportRequest {
  filePath: string
  pages: SlidesPdfPage[]
  widthPx: number
  heightPx: number
  links?: SlidesPdfLink[][]
  fontCss?: string
}

export interface SlidesPdfExportResult {
  ok: boolean
  path?: string
  error?: string
}
