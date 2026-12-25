import type {
  AiChatResponse,
  AiCustomProtocol,
  AiMediaProviderConfig,
  AiMediaProviderId,
  AiMediaProviderMeta,
  AiProviderMeta,
  AiSearchProviderId,
  AiSearchProviderMeta,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  CodexModelCatalog,
} from '@genoffice/ai-provider'
import type { UpdateChannel, UpdateUiState } from './update-api'
import type {
  AttachmentInfo,
  CliContext,
  CliRunRequest,
  CliRunResult,
  KbFileInfo,
  KbReadPage,
  KbSearchHit,
} from '@genoffice/agent-core'
import type { AiPanelPrefs } from '@genoffice/ui/ai-panel-prefs'
import type { RecentEntry, RecentPage, RecentQuery } from '@genoffice/api-contract'
import type {
  AccountLoginEvent,
  AccountStatus,
  AuthorNameSetting,
  AutoSaveDefault,
  CloudProjectEntry,
  CloudProjectKind,
  CloudProjectsSnapshot,
  DecisionEndpoint,
  DefaultAppStatus,
  DocTheme,
  FileEntry,
  FileSearchHit,
  FileSearchPage,
  FileSearchQuery,
  FileSearchRerank,
  FileSearchSettings,
  FileSearchSnippetPart,
  FolderEntry,
  FolderListing,
  FolderRoot,
  MoveConflictPolicy,
  MoveResult,
  McpSettings,
  McpStatus,
  NewFileOpts,
  PdfDefaultZoom,
  RenameResult,
  StarPromptAction,
  StarPromptShow,
  UiLanguage,
  UiTheme,
} from '@genoffice/api-contract'
import { HOME_CHANNELS, isCloudflareEndpoint } from '@genoffice/api-contract'

export type { RecentEntry, RecentPage, RecentQuery }
export type { AccountLoginEvent, AccountStatus }
export type {
  AuthorNameSetting,
  AutoSaveDefault,
  CloudProjectEntry,
  CloudProjectKind,
  CloudProjectsSnapshot,
  DecisionEndpoint,
  DefaultAppStatus,
  DocTheme,
  FileEntry,
  FileSearchHit,
  FileSearchPage,
  FileSearchQuery,
  FileSearchRerank,
  FileSearchSettings,
  FileSearchSnippetPart,
  FolderEntry,
  FolderListing,
  FolderRoot,
  MoveConflictPolicy,
  MoveResult,
  McpSettings,
  McpStatus,
  NewFileOpts,
  PdfDefaultZoom,
  RenameResult,
  StarPromptAction,
  StarPromptShow,
  UiLanguage,
  UiTheme,
}
export { HOME_CHANNELS, isCloudflareEndpoint }
import type { MeasurementUnit, MeasurementUnitState } from '@genoffice/ui/measurement'

export interface AttachmentAddResult {
  accepted: AttachmentInfo[]
  /** per-file rejection messages, already localized by the main process */
  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
  totalChars?: number
  text?: string
  offset?: number
}

export interface AttachmentImageResult {
  ok: boolean
  /** raw base64 (no data: URL prefix) */
  base64?: string
  mime?: string
  error?: string
}

/** UI language / theme / author / auto-save types live in @genoffice/api-contract. */

/** mirrors AUTHOR_NAME_MAX in @genoffice/electron-utils (the renderer cannot import it) */
export const AUTHOR_NAME_MAX = 120

/**
 * The ceilings a delimited import (a .csv/.tsv opened as a workbook) may
 * reach, in megabytes. The core owns them (the gateway's csv-limits); the
 * shell offers them as a setting.
 */
export {
  CSV_IMPORT_DEFAULT_LIMIT_MB,
  CSV_IMPORT_LIMIT_CHOICES_MB,
} from '@genoffice/xlsx-gateway/gateway/csv-limits'

// McpStatus lives in @genoffice/api-contract and is re-exported above.

// RecentEntry / RecentQuery / RecentPage are shared with backend-core through
// @genoffice/api-contract and re-exported above.

// Recent / FileSearch / folder-tree types live in @genoffice/api-contract and
// are re-exported above.

/**
 * Default-app ownership of the Office document types. `others` lists the apps
 * (display names) currently holding at least one type; `manualOnly` means the
 * platform (Windows) only lets us open the system page.
 */
// (DefaultAppStatus is re-exported from @genoffice/api-contract)

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}

export interface HomeApi {
  /** unified recents across document types, newest first (paged) */
  recents(query?: RecentQuery): Promise<RecentPage>
  /** search indexed files by name, folder and content */
  searchFiles(query: FileSearchQuery): Promise<FileSearchPage>
  /** decision-model order for the hits currently shown (≤ 20 paths); null when reranking is off or unavailable */
  rerankSearch(query: { q: string; paths: string[] }): Promise<FileSearchRerank | null>
  getFileSearchSettings(): Promise<FileSearchSettings>
  setFileSearchSettings(patch: Partial<FileSearchSettings>): Promise<FileSearchSettings>
  /** one two-document judgement against the (possibly unsaved) settings */
  testFileSearchRerank(settings: FileSearchSettings): Promise<{ ok: boolean; error?: string }>
  /** starred files (independent of the recent list), newest first (paged) */
  starred(query?: RecentQuery): Promise<RecentPage>
  /** starred group names that currently have at least one file, in creation order */
  starredGroups(): Promise<string[]>
  /** put each starred path into `group` (null = remove from its group) */
  setStarredGroup(paths: string[], group: string | null): Promise<void>
  /** stat a specific set of paths (project view); unstat-able files come back flagged `missing` */
  statPaths(paths: string[]): Promise<RecentEntry[]>
  /** star / unstar a file */
  toggleStar(path: string): Promise<void>
  // ---- knowledge-base ask panel: the reader's starred corpus, askable ----
  /** the starred corpus as the AI's knowledge base */
  kbList(): Promise<KbFileInfo[]>
  /** the skills the user installed into GenOffice */
  skillsList(): Promise<UserSkillEntry[]>
  /** one installed skill's body, by name */
  skillText(name: string): Promise<string>
  /** open Settings › Integrations (the skills list) */
  openSkillsSettings(): Promise<void>
  /** full-text search over the corpus */
  kbSearch(query: { q: string; limit?: number }): Promise<KbSearchHit[]>
  /** one page of a corpus file's parsed text (path must be in kbList) */
  kbRead(path: string, offset: number): Promise<KbReadPage>
  /** let this view read a corpus file as an attachment (path must be in kbList) */
  kbGrantMention(path: string): Promise<boolean>
  /** write the AI's markdown as a new .md / .docx in the save folder; resolves to its path */
  kbCreateDocument(request: {
    title: string
    format: 'md' | 'docx'
    content: string
  }): Promise<{ path: string }>
  /** the work and output directories the Ask AI CLI tools use for one conversation */
  kbCliContext(sessionId: string): Promise<CliContext>
  /** run the bundled genoffice CLI for one conversation (confined; see main/home-cli.ts);
   *  `sources` are the attached files whose folders the CLI may read */
  kbRunCli(
    sessionId: string,
    request: CliRunRequest & { sources?: string[] },
  ): Promise<CliRunResult>
  /** chat attachments: the files:* handlers Docs registers in the shell main process */
  pickAttachments(): Promise<AttachmentAddResult | null>
  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>
  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>
  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>
  readAttachmentImage(path: string): Promise<AttachmentImageResult>
  /** the user's AI provider settings (shared with every app's panel) */
  aiGetSettings(): Promise<AiSettings>
  /** one streamed model turn over the shared ai:stream handler */
  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>
  /** subscribe to stream chunks; returns unsubscribe */
  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void
  /** Genspark login state (the default provider's auth source) */
  aiGskStatus(): Promise<{ loggedIn: boolean; email?: string }>
  /** open an existing file, routing to the right module by extension */
  openHelp(): Promise<void>
  openPath(path: string, opts?: { page?: number }): Promise<void>
  /** file picker accepting every supported extension, then routes */
  browse(): Promise<void>
  /** open a docs window at its start screen; `dir` = folder the first save should land in */
  newDoc(opts?: NewFileOpts): Promise<void>
  /** open a sheets window */
  newSheet(opts?: NewFileOpts): Promise<void>
  /** open a slides tab at its start screen (open-a-pptx) */
  newSlide(opts?: NewFileOpts): Promise<void>
  /** open a blank markdown editor tab */
  newMarkdown(opts?: NewFileOpts): Promise<void>
  /** open a blank html editor tab */
  newHtml(opts?: NewFileOpts): Promise<void>
  newWhiteboard(opts?: NewFileOpts): Promise<void>
  /** create a blank single-page PDF in the default save folder and open it */
  newPdf(opts?: NewFileOpts): Promise<void>
  /** drop entries from the recent list (does not touch the files) */
  removeRecent(paths: string[]): Promise<void>
  /** unstar files in bulk (Starred view selection bar); the recents list and the files are untouched */
  unstarPaths(paths: string[]): Promise<void>
  /** star the documents directly in a folder (genoffice#3167); resolves to how many were newly starred */
  starFolderFiles?(dir: string): Promise<number>
  /** reveal the file in Finder / Explorer */
  revealPath(path: string): Promise<void>
  /** rename the file on disk (same directory) and update the recent list */
  renameFile(path: string, newName: string): Promise<RenameResult>
  /** copy the file next to itself (localized "copy" suffix before .ext) and record it as recent */
  duplicateFile(path: string): Promise<void>
  /** move files to the trash and drop them from the recent list */
  deleteFiles(paths: string[]): Promise<void>
  /** open the OS trash, where deleted files can be restored */
  openTrash(): Promise<void>
  /** the tree roots: the default save folder first, then the folders the user added */
  folderRoots(): Promise<FolderRoot[]>
  /** directory picker; the chosen folder joins the tree in place (nothing is copied or moved) */
  addFolderRoot(): Promise<FolderRoot | null>
  /** OS paths dropped on the Folders panel: folders join the tree, documents open */
  dropFolderRoots(paths: string[]): Promise<FolderRoot[]>
  /** take an added folder off the list; the disk is untouched */
  removeFolderRoot(path: string): Promise<void>
  /** absolute path of a File from an OS drag (Electron webUtils) */
  pathForFile(file: File): string
  /** one level of the tree: sub-folders + supported files directly inside `dir` */
  listFolder(dir: string): Promise<FolderListing>
  /** create `parent/name`; resolves to the new path */
  createFolder(parent: string, name: string): Promise<RenameResult>
  /** rename a folder in place (files inside keep their recents/stars/chat history) */
  renameFolder(dir: string, newName: string): Promise<RenameResult>
  /** move files and/or folders into `targetDir` */
  movePaths(paths: string[], targetDir: string, onConflict: MoveConflictPolicy): Promise<MoveResult>
  /** move a folder (and everything inside) to the trash */
  deleteFolder(dir: string): Promise<void>
  /** a folder under the root changed on disk (created/renamed/deleted/moved, from anywhere) */
  onFolderChanged(handler: (dirs: string[]) => void): () => void
  /** current UI language (persisted in userData/app-settings.json) */
  getLanguage(): Promise<UiLanguage>
  /** switch + persist the UI language; main rebuilds its menus to match */
  setLanguage(lang: UiLanguage): Promise<void>
  /** current update channel (persisted in userData/app-settings.json; default 'stable') */
  getUpdateChannel(): Promise<UpdateChannel>
  /** switch + persist the update channel; triggers an immediate update check */
  setUpdateChannel(channel: UpdateChannel): Promise<void>
  /** whether the launch and periodic background update checks run (default on) */
  getAutoUpdateCheck(): Promise<boolean>
  setAutoUpdateCheck(on: boolean): Promise<void>
  /** background checks download quietly and install on quit instead of showing the card (default off) */
  getSilentInstallUpdate(): Promise<boolean>
  setSilentInstallUpdate(on: boolean): Promise<void>
  /** Genspark account status (gsk login state; to be upgraded to a signup/account system later) */
  accountStatus(): Promise<AccountStatus>
  /** start Genspark login (opens the browser; accountStatus flips to logged-in on completion); returns whether the launch succeeded */
  accountLogin(): Promise<boolean>
  /** progress events for the login started via accountLogin; returns an unsubscribe */
  onAccountLogin(handler: (ev: AccountLoginEvent) => void): () => void
  /** a tab asked for the settings modal (composer model chip → AI Model section) */
  onOpenSettings(handler: (target: { section: string }) => void): () => void
  /** re-open the pending login auth URL in the default browser (rescue when auto-open failed) */
  openLoginUrl(): Promise<void>
  /** log out (clears the saved API key; the login state is shared globally with the gsk CLI) */
  accountLogout(): Promise<void>
  /** app version (from package.json / electron app.getVersion) */
  getAppVersion(): Promise<string>
  /** live updater state (null until an update was first seen); Settings → About */
  getUpdateState(): Promise<UpdateUiState | null>
  /** re-open the (minimized) update dialog; a not-yet-started download also starts */
  openUpdateDialog(): Promise<boolean>
  onUpdateStateChanged(handler: (state: UpdateUiState) => void): () => void
  /** whether the first-run onboarding has been completed or skipped (persisted in userData/app-settings.json) */
  onboardingSeen(): Promise<boolean>
  /** mark onboarding done; analytics remains enabled unless separately opted out */
  setOnboardingSeen(): Promise<boolean>
  /** current UI theme preference (persisted in userData/app-settings.json) */
  getTheme(): Promise<UiTheme>
  /** switch + persist the UI theme; broadcasts 'app:theme-changed' to all web contents */
  setTheme(theme: UiTheme): Promise<void>
  /** current document page theme preference (genoffice#1811, persisted in userData/app-settings.json) */
  getDocumentTheme(): Promise<DocTheme>
  /** switch + persist the document page theme; broadcasts 'app:document-theme-changed' to all web contents */
  setDocumentTheme(theme: DocTheme): Promise<void>
  /** app-wide measurement unit (rulers and length fields in every editor); explicit = picked, not the region default */
  getMeasurementUnit(): Promise<MeasurementUnitState>
  /** persist the unit (null = follow the UI language); broadcasts 'app:measurement-unit-changed' to all web contents */
  setMeasurementUnit(unit: MeasurementUnit | null): Promise<MeasurementUnitState>
  /** AutoSave default applied by every editor window (persisted in userData/app-settings.json) */
  getAutoSaveDefault(): Promise<AutoSaveDefault>
  /** persist the AutoSave default; broadcasts 'app:auto-save-default-changed' to all web contents */
  setAutoSaveDefault(on: boolean): Promise<void>
  /** the ceiling a delimited import (a .csv/.tsv opened as a workbook) may reach, in MB */
  getCsvImportLimit(): Promise<number>
  /** persist that ceiling; the editors take it at once */
  setCsvImportLimit(mb: number): Promise<void>
  /** whether long-idle background tabs release their renderer once many are open (default on) */
  getTabSleepEnabled(): Promise<boolean>
  setTabSleepEnabled(on: boolean): Promise<void>
  /** whether the documents open at the last close reopen at launch (default off) */
  /** opening a document from Home adds its tab without switching to it (genoffice#2990) */
  getStayOnHome?(): Promise<boolean>
  setStayOnHome?(on: boolean): Promise<void>
  getRestoreLastSession(): Promise<boolean>
  setRestoreLastSession(on: boolean): Promise<void>
  /** folders excluded from recents, search and session restore (genoffice#2844) */
  getExcludedFolders(): Promise<string[]>
  setExcludedFolders(paths: string[]): Promise<string[]>
  /** a directory picker for the exclusion editor; no side effects */
  pickExcludedFolder(): Promise<string | null>
  /** current local MCP server state (running/enabled/port/url) */
  getMcpStatus(): Promise<McpStatus>
  /** enable/disable the MCP server and/or change its port/background/logging; applies and persists, returns the new state */
  setMcpSettings(patch: {
    enabled?: boolean
    port?: number
    background?: boolean
    logging?: boolean
  }): Promise<McpStatus>
  /** last MCP log lines (empty when logging has never been on) */
  getMcpLogs(): Promise<string[]>
  /** truncate the MCP log file */
  clearMcpLogs(): Promise<void>
  /** reveal the MCP log file in the file manager (created empty when missing) */
  openMcpLogFile(): Promise<void>
  /** whether anonymous usage statistics are enabled (default true in official builds) */
  getAnalyticsEnabled(): Promise<boolean>
  /** persist an explicit analytics opt-in or opt-out */
  setAnalyticsEnabled(enabled: boolean): Promise<boolean>
  /** name on comments and tracked changes; `value` is the stored override ('' = use `fallback`, the OS account) */
  getAuthorName(): Promise<AuthorNameSetting>
  getLegacyImportPrompt(): Promise<boolean>
  setLegacyImportPrompt(prompt: boolean): Promise<boolean>
  /** Settings → General default zoom for PDFs without a remembered position */
  getPdfDefaultZoom(): Promise<PdfDefaultZoom>
  setPdfDefaultZoom(zoom: PdfDefaultZoom): Promise<PdfDefaultZoom>
  /** persist; broadcasts 'app:author-name-changed' (the effective name) to all web contents */
  setAuthorName(value: string): Promise<AuthorNameSetting>
  /** AI panel text size + chat-input spellcheck (persisted in userData/app-settings.json) */
  getAiPanelPrefs(): Promise<AiPanelPrefs>
  /** merge + persist; broadcasts 'app:ai-panel-prefs-changed' to all web contents */
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  /** effective default save folder for new/untitled files (configured in userData/app-settings.json, falls back to <Documents>/GenOffice) */
  getDefaultSaveDir(): Promise<string>
  /** directory picker to change the default save folder; resolves to the new folder, or null when canceled or the pick was unusable */
  pickDefaultSaveDir(): Promise<string | null>
  /** who opens .docx/.xlsx/.pptx today (Settings → General "default app" row) */
  getDefaultAppStatus(): Promise<DefaultAppStatus>
  /** claim the Office types (mac/linux) or open the system Default Apps page (win); resolves to the refreshed status */
  setDefaultApp(): Promise<DefaultAppStatus>
  /** theme switched anywhere (broadcast from the main process) */
  onThemeChanged(handler: (theme: UiTheme) => void): () => void
  /** document page theme switched anywhere (broadcast from the main process) */
  onDocumentThemeChanged(handler: (theme: DocTheme) => void): () => void
  /** open the GenTeam community page in the default browser */
  openGenTeam(): Promise<void>
  /** open the Genspark credit-usage page in the default browser */
  openCreditUsage(): Promise<void>
  /** open the public GitHub repository in the default browser */
  openGitHubRepo(): Promise<void>
  /** current stargazer count of the public repo (null while offline / rate-limited) */
  githubStars(): Promise<number | null>
  /** whether the one-time "star us" prompt should show now (show:true also counts as shown);
   * docOpens personalizes the card copy ("you've opened N documents") */
  starPromptShouldShow(): Promise<StarPromptShow>
  /** user reacted to the star prompt; 'starred' resolves it permanently */
  starPromptAction(action: StarPromptAction): Promise<void>
  /** locally stored full cloud project list (instant; null when no store or logged out) */
  cloudProjectsCached(): Promise<CloudProjectsSnapshot | null>
  /** sync the full list from Genspark and return it (1 request when nothing changed); null when the sync failed */
  cloudProjectsSync(): Promise<CloudProjectsSnapshot | null>
  /** open a cloud project (relative '/agents?id=...' URL) in the default browser */
  openCloudProject(projectUrl: string): Promise<void>
  /** AI settings (userData/ai-settings.json, shared by every editor); the genspark key never appears here */
  getAiSettings(): Promise<AiSettings>
  /** persist AI settings; every renderer gets ai:settings-changed and re-reads */
  setAiSettings(settings: AiSettings): Promise<void>
  /** ai-settings.json was rewritten by any renderer (composer model chip, another window) */
  onAiSettingsChanged(handler: () => void): () => void
  /** provider catalog with each fixed endpoint's default base URL (empty for genspark/custom) */
  getAiProviders(): AiCatalogEntry[]
  /** live Codex model catalog discovered through the current or overridden app-server */
  getCodexModels(cliPath?: string): Promise<CodexModelCatalog>
  /** live model list advertised by a user-hosted endpoint, probed on the route its declared protocol speaks; empty when it cannot answer */
  getCustomModels(
    baseUrl: string,
    apiKey?: string,
    api?: AiCustomProtocol,
  ): Promise<CodexModelCatalog>
  /** one-shot round trip against the given (possibly unsaved) settings — the settings-UI connection test */
  testAiSettings(settings: AiSettings): Promise<AiChatResponse>
  /** image generation / media analysis provider catalog */
  getAiMediaProviders(): AiMediaProviderMeta[]
  /** credential check for a (possibly unsaved) media provider; genspark reports the gsk login state */
  testAiMediaSettings(input: {
    provider: AiMediaProviderId
    config: AiMediaProviderConfig
  }): Promise<{ ok: boolean; error?: string }>
  /** web search provider catalog */
  getAiSearchProviders(): AiSearchProviderMeta[]
  /** one minimal query against the given key (genspark reports the gsk login state) */
  testAiSearchSettings(input: {
    provider: AiSearchProviderId
    apiKey: string
  }): Promise<{ ok: boolean; error?: string }>
}

export interface AiCatalogEntry extends AiProviderMeta {
  /** default endpoint for fixed-endpoint providers ('' = model-dependent or user-supplied) */
  defaultBaseUrl: string
}

// Star prompt / cloud types live in @genoffice/api-contract and are re-exported above.

// Folder-tree / rename types live in @genoffice/api-contract and are re-exported above.

export type { HomeChannel } from '@genoffice/api-contract'
