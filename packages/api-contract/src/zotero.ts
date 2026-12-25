/** Read-only items returned by Zotero's local Web API. */
export interface ZoteroLocalItem {
  key: string
  libraryId: number
  title: string
  creators: string
  year: string
  itemType: string
}

export interface ZoteroLocalCollection {
  key: string
  name: string
  parent: string | null
}

export interface ZoteroLocalCiteData {
  key: string
  libraryId: number
  itemData: Record<string, unknown>
  citation: string
}

export const ZOTERO_LOCAL_PAGE = 100

export interface ZoteroLocalItemPage {
  items: ZoteroLocalItem[]
  total: number
}

export type ZoteroLocalErrorCode = 'off' | 'unreachable' | 'bad-response' | 'bad-request'

export type ZoteroLocalResult<T> =
  { ok: true; value: T } | { ok: false; errorCode: ZoteroLocalErrorCode; error: string }

export type ZoteroCommand =
  'addEditCitation' | 'addEditBibliography' | 'refresh' | 'setDocPrefs' | 'removeCodes'

export type ZoteroCommandErrorCode =
  'connection-refused' | 'unsupported-command' | 'operation-failed'

export interface ZoteroCommandResult {
  ok: boolean
  errorCode?: ZoteroCommandErrorCode
  error?: string
}

export interface ZoteroRendererRequest {
  requestId: string
  command: string
  args: unknown[]
}

export interface ZoteroRendererResponse {
  requestId: string
  ok: boolean
  result?: unknown
  error?: string
}
