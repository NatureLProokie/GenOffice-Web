export interface WorkbookPageVariant {
  headerTemplate?: string | undefined
  footerTemplate?: string | undefined
}

export interface WorkbookPdfRequest extends WorkbookPageVariant {
  /** Null only for an untitled sheet with no file session in its renderer. */
  sessionId: string | null
  fileName: string
  html: string
  landscape: boolean
  pageSize: string | { width: number; height: number }
  margins: { top: number; bottom: number; left: number; right: number }
  scale: number
  firstPage?: WorkbookPageVariant | undefined
  evenPages?: WorkbookPageVariant | undefined
  outPath?: string | undefined
  part?: { id: string; index: number; count: number } | undefined
}

export type WorkbookPdfResult = { canceled: true } | { canceled: false; path: string }
