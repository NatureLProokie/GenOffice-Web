/** A tab only exposes its active document, never read-only merge sources. */
export interface WorkbookTab { wcId: number; name: string; path: string }
export interface WorkbookPickSelection {
  pickId: string
  sheetName: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
  rangeType?: number
}
