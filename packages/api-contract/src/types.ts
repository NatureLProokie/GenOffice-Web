/** Payload types shared by the renderer, the web client and backend-core. */

export interface RecentEntry {
  path: string
  name: string
  /** lowercased extension without the dot ('docx' | 'xlsx' | 'pptx') */
  ext: string
  /** last-modified time, ms since epoch */
  mtimeMs: number
  /** file size in bytes */
  sizeBytes: number
  /** whether the user starred this file */
  starred: boolean
  /** the starred group this file belongs to (absent when ungrouped); only
      populated by the starred() query — the other list queries omit it */
  group?: string
  /** the path failed to stat (disconnected drive, moved, deleted) — kept
      listed like Word's recents instead of silently dropped (r158) */
  missing?: boolean
}

/** paged query for the home file lists */
export interface RecentQuery {
  /** number of entries to skip (default 0) */
  offset?: number
  /** page size; 0 returns no entries but still reports totals (default 50) */
  limit?: number
  /** restrict to one extension ('docx' | 'xlsx' | 'pptx'); omit for all */
  ext?: string
  /** starred() only: restrict to one starred group; omit for all */
  group?: string
}

export interface RecentPage {
  entries: RecentEntry[]
  /** total matching the query's ext filter */
  total: number
  /** total ignoring the ext filter (for the sidebar counters) */
  totalAll: number
}

/** one corpus entry as the AI (and the panel) sees it */
export interface KbFile {
  /** absolute path — also the citation target (filenav:///abs/path) */
  path: string
  /** owning folder name ("contracts" in /Users/me/contracts/lease.docx) */
  folder: string
  /** absolute folder path */
  folderPath: string
  name: string
  ext: string
  sizeBytes: number
}

/** search result as the model sees it */
export interface KbSearchHit {
  path: string
  name: string
  ext: string
  folder: string
  snippet: string
}

/** one page of a corpus file's text */
export interface KbReadPage {
  text: string
  /** total parsed characters, so the reader knows whether to page on */
  totalChars: number
  offset: number
}

export type KbCreateFormat = 'md' | 'docx'

export interface KbCreateRequest {
  title: string
  format: KbCreateFormat
  content: string
}

/** outcome of one conversion/info run; `status` keeps the HTTP mapping the CLI layer owned */
export interface ConversionResult {
  status: number
  contentType: string
  /** binary payload (converted file) or text (JSON envelope / error) */
  body: Uint8Array | string
  disposition?: string
}

export interface ConversionRunRequest {
  name: string
  to: string | null
  bytes: Uint8Array | ArrayBuffer | string
}

export interface ConversionInfoRequest {
  name: string
  bytes: Uint8Array | ArrayBuffer | string
}

export type SettingsSnapshot = Record<string, unknown>
export type SettingsPatch = Record<string, unknown>

/** In-document link stamped into an exported PDF. Coordinates use fractions
 * of the page box with a top-left origin. */
export interface PdfInternalLink {
  page: number
  x: number
  y: number
  w: number
  h: number
  toPage: number
  toY: number
}
