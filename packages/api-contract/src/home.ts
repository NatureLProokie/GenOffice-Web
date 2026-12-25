/** Home / file-library types and channel ids shared by the shell renderer and backend-core. */

import type { RecentEntry } from './types'

export type UiLanguage =
  | 'zh'
  | 'en'
  | 'ja'
  | 'ko'
  | 'fr'
  | 'de'
  | 'es'
  | 'th'
  | 'id'
  | 'ru'
  | 'ar'
  | 'pt'
  | 'it'
  | 'pl'
  | 'cs'
  | 'nl'
  | 'ms'
  | 'he'
  | 'hi'
  | 'zh-TW'
  | 'vi'
  | 'tr'
  | 'hu'

/** UI theme preference */
export type UiTheme = 'light' | 'dark' | 'system'

/**
 * Document page theme preference (genoffice#1811): what the editors' canvas/paper does
 * relative to the UI theme. 'follow' reproduces the previous single-theme
 * behavior; 'light'/'dark' pin the paper regardless of the UI theme.
 */
export type DocTheme = 'follow' | 'light' | 'dark'

/** mirrors PDF_DEFAULT_ZOOMS in electron-utils; kept literal so the renderer never pulls node code */
export type PdfDefaultZoom = 'width' | 'page' | 'last'

export interface AuthorNameSetting {
  /** stored override; '' means "use fallback" */
  value: string
  /** the OS account name */
  fallback: string
}

export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

// ---- update channel ----

/** user-selectable update channel; 'stable' maps to the latest.yml feed, 'beta' to beta.yml */
export type UpdateChannel = 'stable' | 'beta'

export function isUpdateChannel(v: unknown): v is UpdateChannel {
  return v === 'stable' || v === 'beta'
}

// ---- file search ----

export interface FileSearchQuery {
  q: string
  /** sidebar filter key ('docx' | 'xlsx' | ...); omit for all */
  ext?: string
  offset?: number
  limit?: number
}

export interface FileSearchSnippetPart {
  text: string
  hit: boolean
}

export interface FileSearchHit extends RecentEntry {
  /** excerpt around the first content match; null when only the name or folder matched */
  snippet: FileSearchSnippetPart[] | null
  /** folded query fragments the file matched; highlight them in the name and folder */
  needles: string[]
}

/** The decision-model routes the app can call; see apps/shell/src/main/file-index/decider.ts. */
export type DecisionEndpoint =
  | 'openrouter'
  | 'direct'
  | 'perplexity'
  | 'perplexity-v12'
  | 'perplexity-flash'
  | 'liquid'
  | 'liquid-ultra'
  | 'openai'
  | 'gemini'
  | 'cloudflare'
  | 'cloudflare-flash'
  | 'kev'
  | 'rizzo'
  | 'custom'

export function isCloudflareEndpoint(endpoint: DecisionEndpoint): boolean {
  return endpoint === 'cloudflare' || endpoint === 'cloudflare-flash'
}

export interface FileSearchSettings {
  /** send the top local hits to a decision model for reranking; default off */
  rerank: boolean
  endpoint: DecisionEndpoint
  /** one API key per endpoint; local endpoints (kev/rizzo/custom) may stay empty */
  keys: Record<DecisionEndpoint, string>
  /** `custom` endpoint only: base URL of a /v1/systemone-compatible server */
  customBaseUrl: string
  /** `custom` endpoint only: model id the server expects */
  customModel: string
  /** `cloudflare`/`cloudflare-flash` only: Workers AI account id */
  cloudflareAccountId: string
  /** `cloudflare`/`cloudflare-flash` only: Workers AI model path */
  cloudflareModel: string
}

export interface FileSearchRerank {
  /** paths in the decision model's order, most relevant first; paths not judged keep their local order after these */
  order: string[]
  /** calibrated 0–2 relevance per judged path */
  scores: Record<string, number>
}

export interface FileSearchPage {
  hits: FileSearchHit[]
  total: number
  index: {
    indexed: number
    pending: number
    scanning: boolean
  }
}

export interface DecisionTestResult {
  ok: boolean
  error?: string
}

// ---- default app ----

export interface DefaultAppStatus {
  state: 'unsupported' | 'unknown' | 'default' | 'other'
  others: string[]
  manualOnly: boolean
}

// ---- star prompt / cloud ----

/** 'starred' = went to GitHub or said "already starred" (never prompt again);
 * 'later' = dismissed this time (already counted as shown by the query) */
export type StarPromptAction = 'starred' | 'later'

export interface StarPromptShow {
  show: boolean
  /** lifetime documents opened — drives the personalized card title */
  docOpens: number
}

export type CloudProjectKind = 'docs' | 'sheets' | 'slides'

export interface CloudProjectEntry {
  projectId: string
  title: string
  /** module kind derived from the API project type ('docs_agent' → 'docs') */
  kind: CloudProjectKind | 'other'
  /** creation time, ms since epoch (0 when unparsable) */
  ctimeMs: number
  /** relative genspark.ai URL ('/agents?id=...') */
  projectUrl: string
}

export interface CloudProjectsSnapshot {
  /** false when gsk is unavailable (CLI missing or not logged in) */
  available: boolean
  /** all projects, newest first */
  projects: CloudProjectEntry[]
  /** ms epoch of the last successful sync (0 when never synced) */
  syncedAt: number
}

export interface AccountStatus {
  /** Local workspace identity and optional third-party AI credentials are separate. */
  workspace?: { role: 'admin' | 'member' }
  loggedIn: boolean
  email?: string
  /** remaining Genspark credits (absent when the balance query failed) */
  creditBalance?: number
}

/** login flow progress pushed from the shell / server to the requesting view */
export interface AccountLoginEvent {
  phase: 'launched' | 'url' | 'success' | 'error'
  url?: string
  expiresInSec?: number
  /** 'network' | 'expired' | raw CLI error text */
  error?: string
}

/** local MCP server settings persisted in app-settings.json */
export interface McpSettings {
  enabled: boolean
  port: number
  /** headless create_docx (no UI) is exposed to clients; default off */
  background: boolean
  /** server/tool activity is written to the log file; default off */
  logging: boolean
}

/** local MCP server state */
export interface McpStatus {
  running: boolean
  enabled: boolean
  port: number
  background: boolean
  logging: boolean
  url: string | null
  capabilities: string[]
  error?: string
}

// ---- folder tree ----

export interface RenameResult {
  ok: boolean
  /** the new absolute path when ok */
  path?: string
  error?: string
}

export interface NewFileOpts {
  /** folder the new file's first save should land in (defaults to the save folder root) */
  dir?: string
}

export type HomeOpenPathResult = 'ok' | 'missing' | 'refused'

export type EditorKind = 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'html' | 'whiteboard'

/** The core selects the editor; the host decides how to show it. Page numbers are one-based. */
export type EditorTarget =
  | { kind: EditorKind; path: string; page?: number }
  | { kind: EditorKind; newFile: NewFileOpts }

export interface FolderRoot {
  path: string
  /** folder name shown on the root row */
  name: string
  /** false when the folder does not exist and cannot be created, or is read-only */
  usable: boolean
  /** the folder exists and can be listed (a read-only or unplugged root is still shown) */
  readable: boolean
  /** an added folder: can be taken off the list; the default save folder cannot */
  removable: boolean
}

export interface FolderEntry {
  path: string
  name: string
  mtimeMs: number
  /** whether it contains at least one visible sub-folder (drives the expand chevron) */
  hasSubfolders: boolean
}

/** a document file listed by the tree (same shape as the home recents rows) */
export interface FileEntry {
  path: string
  name: string
  /** lowercased extension without the dot */
  ext: string
  mtimeMs: number
  sizeBytes: number
  starred: boolean
  /** the path failed to stat */
  missing?: boolean
}

export interface FolderListing {
  dir: string
  folders: FolderEntry[]
  /** supported document files directly inside `dir`, newest first */
  files: FileEntry[]
  /** the directory could not be read (deleted or moved outside the app) */
  missing?: boolean
}

/** what to do when a moved item's name already exists in the target */
export type MoveConflictPolicy = 'ask' | 'replace' | 'keepBoth' | 'skip'

export interface MoveResult {
  /** old path → new path for everything that moved */
  moved: Array<{ from: string; to: string }>
  /** items skipped because the name exists in the target (policy 'ask'/'skip') */
  conflicts: string[]
  /** items that failed for another reason */
  failed: Array<{ path: string; error: string }>
}

export const HOME_CHANNELS = {
  openHelp: 'home:open-help',
  recents: 'home:recents',
  searchFiles: 'home:search-files',
  rerankSearch: 'home:rerank-search',
  getFileSearchSettings: 'home:get-file-search-settings',
  setFileSearchSettings: 'home:set-file-search-settings',
  testFileSearchRerank: 'home:test-file-search-rerank',
  starred: 'home:starred',
  statPaths: 'home:stat-paths',
  toggleStar: 'home:toggle-star',
  unstarPaths: 'home:unstar-paths',
  starFolderFiles: 'home:star-folder-files',
  starredGroups: 'home:starred-groups',
  setStarredGroup: 'home:set-starred-group',
  openPath: 'home:open-path',
  validateOpenPath: 'home:validate-open-path',
  browse: 'home:browse',
  newDoc: 'home:new-doc',
  newSheet: 'home:new-sheet',
  newSlide: 'home:new-slide',
  newMarkdown: 'home:new-markdown',
  newHtml: 'home:new-html',
  newWhiteboard: 'home:new-whiteboard',
  newPdf: 'home:new-pdf',
  removeRecent: 'home:remove-recent',
  revealPath: 'home:reveal-path',
  renameFile: 'home:rename-file',
  duplicateFile: 'home:duplicate-file',
  deleteFiles: 'home:delete-files',
  openTrash: 'home:open-trash',
  folderRoots: 'home:folder-roots',
  addFolderRoot: 'home:folder-root-add',
  dropFolderRoots: 'home:folder-root-drop',
  removeFolderRoot: 'home:folder-root-remove',
  listFolder: 'home:folder-list',
  createFolder: 'home:folder-create',
  renameFolder: 'home:folder-rename',
  movePaths: 'home:move-paths',
  deleteFolder: 'home:folder-delete',
  folderChanged: 'home:folder-changed',
  getLanguage: 'home:get-language',
  setLanguage: 'home:set-language',
  getUpdateChannel: 'home:get-update-channel',
  setUpdateChannel: 'home:set-update-channel',
  getAutoUpdateCheck: 'home:get-auto-update-check',
  setAutoUpdateCheck: 'home:set-auto-update-check',
  getSilentInstallUpdate: 'home:get-silent-install-update',
  setSilentInstallUpdate: 'home:set-silent-install-update',
  accountStatus: 'home:account-status',
  accountLogin: 'home:account-login',
  accountLoginEvent: 'home:account-login-event',
  openSettings: 'home:open-settings',
  accountLoginOpenUrl: 'home:account-login-open-url',
  accountLogout: 'home:account-logout',
  getAppVersion: 'home:get-app-version',
  onboardingSeen: 'home:onboarding-seen',
  setOnboardingSeen: 'home:set-onboarding-seen',
  getTheme: 'home:get-theme',
  setTheme: 'home:set-theme',
  getDocumentTheme: 'home:get-document-theme',
  setDocumentTheme: 'home:set-document-theme',
  getAutoSaveDefault: 'home:get-auto-save-default',
  setAutoSaveDefault: 'home:set-auto-save-default',
  getCsvImportLimit: 'home:get-csv-import-limit',
  setCsvImportLimit: 'home:set-csv-import-limit',
  getTabSleepEnabled: 'home:get-tab-sleep-enabled',
  setTabSleepEnabled: 'home:set-tab-sleep-enabled',
  getStayOnHome: 'home:get-stay-on-home',
  setStayOnHome: 'home:set-stay-on-home',
  getRestoreLastSession: 'home:get-restore-last-session',
  setRestoreLastSession: 'home:set-restore-last-session',
  getExcludedFolders: 'home:get-excluded-folders',
  setExcludedFolders: 'home:set-excluded-folders',
  pickExcludedFolder: 'home:pick-excluded-folder',
  getMcpStatus: 'home:get-mcp-status',
  setMcpSettings: 'home:set-mcp-settings',
  getMcpLogs: 'home:get-mcp-logs',
  clearMcpLogs: 'home:clear-mcp-logs',
  openMcpLogFile: 'home:open-mcp-log-file',
  getAnalyticsEnabled: 'home:get-analytics-enabled',
  setAnalyticsEnabled: 'home:set-analytics-enabled',
  getAuthorName: 'home:get-author-name',
  getLegacyImportPrompt: 'home:get-legacy-import-prompt',
  setLegacyImportPrompt: 'home:set-legacy-import-prompt',
  getPdfDefaultZoom: 'home:get-pdf-default-zoom',
  setPdfDefaultZoom: 'home:set-pdf-default-zoom',
  setAuthorName: 'home:set-author-name',
  getAiPanelPrefs: 'home:get-ai-panel-prefs',
  setAiPanelPrefs: 'home:set-ai-panel-prefs',
  getDefaultSaveDir: 'home:get-default-save-dir',
  getDefaultAppStatus: 'home:get-default-app-status',
  setDefaultApp: 'home:set-default-app',
  pickDefaultSaveDir: 'home:pick-default-save-dir',
  openGenTeam: 'home:open-genteam',
  openCreditUsage: 'home:open-credit-usage',
  openGitHubRepo: 'home:open-github-repo',
  githubStars: 'home:github-stars',
  starPromptShouldShow: 'home:star-prompt-should-show',
  starPromptAction: 'home:star-prompt-action',
  cloudProjects: 'home:cloud-projects',
  cloudProjectsCached: 'home:cloud-projects-cached',
  openCloudProject: 'home:open-cloud-project',
} as const

export type HomeChannel = (typeof HOME_CHANNELS)[keyof typeof HOME_CHANNELS]
