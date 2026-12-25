import type { AnimationItem, ShapeKey, SetAnimationsOp } from './slides-animations'
import type {SlidesTransaction,SlidesTransactionResult} from './slides-transaction'
import type * as Pdf from './pdf-editing'
import type {
  AccountStatus,
  CloudProjectsSnapshot,
  DecisionTestResult,
  DefaultAppStatus,
  FileSearchPage,
  FileSearchRerank,
  FileSearchSettings,
  FolderListing,
  FolderRoot,
  MoveResult,
  McpStatus,
  RenameResult,
  StarPromptShow,
  HomeOpenPathResult,
  EditorTarget,
  NewFileOpts,
} from './home'
import type {
  ConversionInfoRequest,
  ConversionResult,
  ConversionRunRequest,
  KbCreateRequest,
  KbFile,
  KbReadPage,
  KbSearchHit,
  RecentEntry,
  RecentPage,
  SettingsPatch,
  SettingsSnapshot,
} from './types'
import type { ProjectApi } from '@genoffice/project-store'
import type {
  ZoteroLocalCiteData,
  ZoteroLocalCollection,
  ZoteroLocalItem,
  ZoteroLocalItemPage,
  ZoteroLocalResult,
  ZoteroCommand,
  ZoteroCommandResult,
  ZoteroRendererResponse,
} from './zotero'
import type { AttachmentAddResult, AttachmentImageResult, AttachmentReadResult } from './docs'
import type { MarkdownRpcContract } from './markdown-rpc'
import type { HtmlRpcContract } from './html-rpc'
import type { IntegrationsRpcContract, UserSkillsRpcContract } from './integrations'
import type { WorkbookTab, WorkbookPickSelection } from './workbook-picker'
import type { WorkbookPdfRequest, WorkbookPdfResult } from './workbook-pdf'
import type {
  ActionFileLabels,
  InsertObjectOp,
  LinkedDeckRef,
  LinkedDeck,
  ShowInkOp,
} from './slides-objects'
import type { SlidesPrivateFontFace, SlidesFontCatalogEntry } from './slides-fonts'
import type { SlidesPdfExportRequest, SlidesPdfExportResult } from './slides-export'
import type { PdfOfficeConvertRequest, PdfOfficeConvertResult } from './pdf-office'
import type { PdfOfficeFormat, PdfOfficeRunRequest, PdfOfficeRunResult } from './pdf-office'
import type {
  CreateDocumentResult,
  SlidesCreateDocumentRequest,
  WorkbookCreateDocumentRequest,
} from './document-create'

type ProjectMethod<K extends keyof ProjectApi> = {
  params: Parameters<ProjectApi[K]>[0]
  result: Awaited<ReturnType<ProjectApi[K]>>
}

/** Channel / method names defined in the original contract; home channels live in HOME_CHANNELS. */
export const API_METHODS = {
  appGetLanguage: 'app:get-language',
  homeValidateOpenPath: 'home:validate-open-path',
  settingsRead: 'settings:read',
  settingsWrite: 'settings:write',
  kbList: 'kb:list',
  kbSearch: 'kb:search',
  kbGrantMention: 'kb:grant-mention',
  kbRead: 'kb:read',
  kbCreateDocument: 'kb:create-document',
  conversionRun: 'conversion:run',
  conversionInfo: 'conversion:info',
  projectResolveChat: 'project:resolveChat',
  projectAppendChat: 'project:appendChat',
  projectLoadChat: 'project:loadChat',
  projectRebindChat: 'project:rebindChat',
  projectListChats: 'project:listChats',
  projectDeleteChat: 'project:deleteChat',
  aiGetSettings: 'ai:get-settings',
  aiGskStatus: 'ai:gsk-status',
  aiGskLogin: 'ai:gsk-login',
  aiSetSettings: 'ai:set-settings',
  aiCodexModels: 'ai:codex-models',
  aiCustomModels: 'ai:custom-models',
  aiStream: 'ai:stream',
  aiStreamCancel: 'ai:stream-cancel',
  aiWebSearch: 'ai:web-search',
  aiImageSearch: 'ai:image-search',
  aiSearchTest: 'ai:search-test',
  aiMediaTest: 'ai:media-test',
  aiChat: 'ai:chat',
  aiSaveSidecar: 'ai:save-sidecar',
  aiLoadSidecar: 'ai:load-sidecar',
  aiSaveStyleTemplate: 'ai:save-style-template',
  aiListStyleTemplates: 'ai:list-style-templates',
  aiLoadStyleTemplate: 'ai:load-style-template',
  docsRecent: 'docs:recent',
  slidesRecent: 'slides:recent',
  docsConsumePendingOpen: 'docs:consume-pending-open',
  docsOpenResultTab: 'docs:open-result-tab',
  docsConfirmDocumentReplace: 'docs:confirm-document-replace',
  docsCloseCheckResult: 'docs:close-check-result',
  docsCloseSaveResult: 'docs:close-save-result',
  docsConsumeNewBlank: 'docs:consume-new-blank',
  docsConsumeAiDocContent: 'docs:consume-ai-doc-content',
  docsConsumeHeadlessExport: 'docs:consume-headless-export',
  docsOpenDecrypt: 'docs:open-decrypt',
  docsOpen: 'docs:open',
  docsOpenPath: 'docs:open-path',
  docsFileInfo: 'docs:file-info',
  docsListThemes: 'docs:list-themes',
  docsSaveTheme: 'docs:save-theme',
  docsDeleteTheme: 'docs:delete-theme',
  docsPickTheme: 'docs:pick-theme',
  docsListTemplates: 'docs:list-templates',
  docsSaveTemplate: 'docs:save-template',
  docsOpenTemplate: 'docs:open-template',
  docsOpenTemplateDecrypt: 'docs:open-template-decrypt',
  docsCreateDocument: 'docs:create-document',
  docsAltChunkHtmlToDocx: 'docs:altchunk-html-to-docx',
  docsPrintPdfBuffer: 'docs:print-pdf-buffer',
  docsExportPdf: 'docs:export-pdf',
  docsSaveMergedPdf: 'docs:save-merged-pdf',
  docsPickExportImagesTarget: 'docs:pick-export-images-target',
  docsTakeExportPdf: 'docs:take-export-pdf',
  docsWriteExportImage: 'docs:write-export-image',
  docsPickDocx: 'docs:pick-docx',
  docsPickLinkFile: 'docs:pick-link-file',
  docsOrganizerOpen: 'docs:organizer-open',
  docsOrganizerSave: 'docs:organizer-save',
  docsExportHtml: 'docs:export-html',
  docsExportMarkdown: 'docs:export-markdown',
  docsKeyOverrides: 'docs:key-overrides',
  docsSetKeyOverrides: 'docs:set-key-overrides',
  docsRenameDoc: 'docs:rename-doc',
  docsMoveDoc: 'docs:move-doc',
  docsMergeDataSource: 'docs:merge-data-source',
  docsMergeOutput: 'docs:merge-output',
  docsPickImage: 'docs:pick-image',
  filesPick: 'files:pick',
  filesAdd: 'files:add',
  filesRead: 'files:read',
  filesReadImage: 'files:read-image',
  filesAddPastedImage: 'files:add-pasted-image',
  docsReadLinkSource: 'docs:read-link-source',
  docsLinkSourceOffer: 'docs:link-source-offer',
  docsLinkSourceMarked: 'docs:link-source-marked',
  docsLinkSourceClaim: 'docs:link-source-claim',
  docsAnalyzeMedia: 'docs:analyze-media',
  docsAiGenerateImage: 'docs:ai-generate-image',
  aiFetchImage: 'ai:fetch-image',
  aiGenerateImage: 'ai:generate-image',
  aiAnalyzeMedia: 'ai:analyze-media',
  aiInsertImageUrl: 'ai:insert-image-url',
  aiReplacePictureUrl: 'ai:replace-picture-url',
  aiLogRunFailure: 'ai:log-run-failure',
  sheetsAiGenerateImage: 'sheets:ai-generate-image',
  docsSaveTo: 'docs:save-to',
  docsFontMetrics: 'docs:font-metrics',
  docsFontAliases: 'docs:font-aliases',
  docsSystemLocale: 'docs:system-locale',
  docsSetPassword: 'docs:set-password',
  docsPasswordIntentRevision: 'docs:password-intent-revision',
  docsDiscardPasswordIntents: 'docs:discard-password-intents',
  docsSave: 'docs:save',
  docsSaveAs: 'docs:save-as',
  docsSaveImageAs: 'docs:save-image-as',
  docsSaveNew: 'docs:save-new',
  docsWriteRecovery: 'docs:write-recovery',
  sheetsConsumeNewBlank: 'sheets:consume-new-blank',
  sheetsHasQueuedWorkbook: 'sheets:has-queued-workbook',
  sheetsConsumeHeadlessExport: 'sheets:consume-headless-export',
  sheetsIsHeadlessExport: 'sheets:is-headless-export',
  slidesConsumeHeadlessExport: 'slides:consume-headless-export',
  slidesConsumePendingOpen: 'slides:consume-pending-open',
  slidesOpen: 'slides:open',
  slidesOpenPath: 'slides:open-path',
  slidesNewBlank: 'slides:new-blank',
  slidesPrivateFontFaces: 'slides:private-font-faces',
  slidesPrivateFontData: 'slides:private-font-data',
  slidesFontCatalog: 'slides:font-catalog',
  slidesFontDownload: 'slides:font-download',
  slidesFontInstallLocal: 'slides:font-install-local',
  slidesFontMissing: 'slides:font-missing',
  slidesAddElement: 'slides:add-element',
  slidesAddImageBytes: 'slides:add-image-bytes',
  slidesPickPictureFile: 'slides:pick-picture-file',
  slidesPickObjectFile: 'slides:pick-object-file',
  slidesInsertObject: 'slides:insert-object',
  slidesOpenObject: 'slides:open-object',
  slidesOpenActionFile: 'slides:open-action-file',
  slidesOpenLinkedDeck: 'slides:open-linked-deck',
  slidesActivateLinkedDeck: 'slides:activate-linked-deck',
  slidesKeepLinkedDeckInk: 'slides:keep-linked-deck-ink',
  slidesLinkedDeckSlides: 'slides:linked-deck-slides',
  slidesCloseLinkedDeck: 'slides:close-linked-deck',
  slidesInsertImage: 'slides:insert-image',
  slidesPickModel3d: 'slides:pick-model3d',
  slidesInsertMedia: 'slides:insert-media',
  slidesAddMediaBytes: 'slides:add-media-bytes',
  slidesPickSoundFile: 'slides:pick-sound-file',
  slidesPickActionFile: 'slides:pick-action-file',
  slidesLocalPageGenerate: 'slides:local-page-generate',
  slidesLocalPageDraft: 'slides:local-page-draft',
  slidesLandGeneratedPages: 'slides:land-generated-pages',
  slidesImportOutline: 'slides:import-outline',
  slidesPickExportDir: 'slides:pick-export-dir',
  slidesExportImages: 'slides:export-images',
  slidesPickExportPdfPath: 'slides:pick-export-pdf-path',
  slidesExportPdf: 'slides:export-pdf',
  pdfConvertOfficeBytes: 'pdf:convert-office-bytes',
  pdfPaperSizes: 'pdf:paper-sizes',
  pdfImposePrint: 'pdf:impose-print',
  pdfReleasePrintSheets: 'pdf:release-print-sheets',
  shellOpenExternal: 'shell:open-external',
  slidesPickExportVideoPath: 'slides:pick-export-video-path',
  slidesSavePicture: 'slides:save-picture',
  slidesVideoFileOpen: 'slides:video-file-open',
  slidesVideoFileWrite: 'slides:video-file-write',
  slidesVideoFileClose: 'slides:video-file-close',
  slidesFilesPick: 'slides:files-pick',
  slidesFilesAdd: 'slides:files-add',
  slidesFilesAddPastedImage: 'slides:files-add-pasted-image',
  slidesFilesRead: 'slides:files-read',
  slidesFilesReadImage: 'slides:files-read-image',
  slidesAddInk: 'slides:add-ink',
  slidesReplaceInk: 'slides:replace-ink',
  slidesAddInkToSlides: 'slides:add-ink-to-slides',
  slidesDeleteInk: 'slides:delete-ink',
  slidesAddChart: 'slides:add-chart',
  slidesAddSmartArt: 'slides:add-smartart',
  slidesAddModel3d: 'slides:add-model3d',
  slidesReplacePictureBytes: 'slides:replace-picture-bytes',
  slidesEditPictureOpacity: 'slides:edit-picture-opacity',
  slidesEditPictureSrcRect: 'slides:edit-picture-src-rect',
  slidesEditPictureSrcRects: 'slides:edit-picture-src-rects',
  slidesEditTableStyle: 'slides:edit-table-style',
  slidesFormatPicture: 'slides:format-picture',
  slidesCompressPictures: 'slides:compress-pictures',
  slidesAddBlankSlide: 'slides:add-blank-slide',
  slidesAddSlide: 'slides:add-slide',
  slidesAddSlideWithLayout: 'slides:add-slide-with-layout',
  slidesGetRenderSlides: 'slides:get-render-slides',
  slidesGetLayouts: 'slides:get-layouts',
  slidesGetTransitionInfo: 'slides:get-transition-info',
  slidesGetTransition: 'slides:get-transition',
  slidesGetAnimations: 'slides:get-animations',
  slidesGetCustomShows: 'slides:get-custom-shows',
  slidesGetSections: 'slides:get-sections',
  slidesGetShapeKeys: 'slides:get-shape-keys',
  slidesGetNotes: 'slides:get-notes',
  slidesGetNotesEquations: 'slides:get-notes-equations',
  slidesGetComments: 'slides:get-comments',
  slidesGetSlideSize: 'slides:get-slide-size',
  slidesSetSlideSize: 'slides:set-slide-size',
  slidesGetViewSettings: 'slides:get-view-settings',
  slidesSetViewSettings: 'slides:set-view-settings',
  slidesGetShowSetup: 'slides:get-show-setup',
  slidesSetShowSetup: 'slides:set-show-setup',
  slidesSetNotes: 'slides:set-notes',
  slidesSetTransition: 'slides:set-transition',
  slidesSetTransitionOptions: 'slides:set-transition-options',
  slidesSetAnimations: 'slides:set-animations',
  slidesSetSections: 'slides:set-sections',
  slidesAddSection: 'slides:add-section',
  slidesRenameSection: 'slides:rename-section',
  slidesRemoveSection: 'slides:remove-section',
  slidesRemoveSectionSlides: 'slides:remove-section-slides',
  slidesMoveSection: 'slides:move-section',
  slidesAddComment: 'slides:add-comment',
  slidesDeleteComment: 'slides:delete-comment',
  slidesSetCustomShows: 'slides:set-custom-shows',
  slidesDeleteElement: 'slides:delete-element',
  slidesDeleteElements: 'slides:delete-elements',
  slidesSetElementFont: 'slides:set-element-font',
  slidesSetElementParagraphFormat: 'slides:set-element-paragraph-format',
  slidesEditTransform: 'slides:edit-transform',
  slidesEditTransformMulti: 'slides:edit-transform-multi',
  slidesEditConnectorEndpoints: 'slides:edit-connector-endpoints',
  slidesBatchEditTransform: 'slides:batch-edit-transform',
  slidesCancelTransformPreview: 'slides:cancel-transform-preview',
  slidesSetHidden: 'slides:set-hidden',
  slidesSetSlidesHidden: 'slides:set-slides-hidden',
  slidesReorderElement: 'slides:reorder-element',
  slidesListObjects: 'slides:list-objects',
  slidesSetObjectsHidden: 'slides:set-objects-hidden',
  slidesGetAltText: 'slides:get-alt-text',
  slidesSetAltText: 'slides:set-alt-text',
  slidesChangeShape: 'slides:change-shape',
  slidesSetShapeAdjust: 'slides:set-shape-adjust',
  slidesSetShapeGeometry: 'slides:set-shape-geometry',
  slidesFlipElements: 'slides:flip-elements',
  slidesApplyEditScript: 'slides:apply-edit-script',
  slidesSetTextAnchor: 'slides:set-text-anchor',
  slidesSetTableCellAnchor: 'slides:set-table-cell-anchor',
  slidesSetTableCellMargins: 'slides:set-table-cell-margins',
  slidesSetTableCellVert: 'slides:set-table-cell-vert',
  slidesSetTableColWidth: 'slides:set-table-col-width',
  slidesGroupElements: 'slides:group-elements',
  slidesUngroupElement: 'slides:ungroup-element',
  slidesMergeShapes: 'slides:merge-shapes',
  slidesConvertToSmartArt: 'slides:convert-to-smartart',
  slidesSmartArtEdit: 'slides:smartart-edit',
  slidesSetLink: 'slides:set-link',
  slidesGetLink: 'slides:get-link',
  slidesGetSlideLinks: 'slides:get-slide-links',
  slidesGetRunLinks: 'slides:get-run-links',
  slidesGetActions: 'slides:get-actions',
  slidesGetSlideActions: 'slides:get-slide-actions',
  slidesSetActions: 'slides:set-actions',
  slidesRenameFile: 'slides:rename-file',
  slidesMoveFile: 'slides:move-file',
  slidesApplyHeaderFooter: 'slides:apply-header-footer',
  slidesEquationLatex: 'slides:equation-latex',
  slidesInsertEquation: 'slides:insert-equation',
  slidesSetEffects: 'slides:set-effects',
  slidesSetTextEffects: 'slides:set-text-effects',
  slidesRerouteConnectors: 'slides:reroute-connectors',
  slidesApplyTransitionToAll: 'slides:apply-transition-to-all',
  slidesSetAdvanceTimes: 'slides:set-advance-times',
  slidesSetTransitionSound: 'slides:set-transition-sound',
  slidesGetTransitionSoundUrl: 'slides:get-transition-sound-url',
  slidesSaveRecording: 'slides:save-recording',
  slidesClearNarration: 'slides:clear-narration',
  slidesGetProperties: 'slides:get-properties',
  slidesGetThemeColors: 'slides:get-theme-colors',
  slidesGetThemePalette: 'slides:get-theme-palette',
  slidesApplyTheme: 'slides:apply-theme',
  slidesSetThemeColors: 'slides:set-theme-colors',
  slidesSetProperties: 'slides:set-properties',
  slidesGetReadOnly: 'slides:get-read-only',
  slidesSetReadOnly: 'slides:set-read-only',
  slidesSetReadOnlyRecommended: 'slides:set-read-only-recommended',
  slidesGetPageHeaderFooter: 'slides:get-page-header-footer',
  slidesGetHeaderFooter: 'slides:get-header-footer',
  slidesApplyPageHeaderFooter: 'slides:apply-page-header-footer',
  slidesGetShowTiming: 'slides:get-show-timing',
  slidesGetEffectSoundUrl: 'slides:get-effect-sound-url',
  slidesGetActionSoundUrl: 'slides:get-action-sound-url',
  slidesGetMediaData: 'slides:media-data',
  slidesGetModel3dData: 'slides:model3d-data',
  slidesSetModel3dView: 'slides:set-model3d-view',
  slidesNotesPageTexts: 'slides:notes-page-texts',
  slidesHandoutPageTexts: 'slides:handout-page-texts',
  slidesGetHandoutSetup: 'slides:handout-setup',
  slidesGetNotesPageFrames: 'slides:notes-page-frames',
  slidesMasterSetPlaceholder: 'slides:master-set-placeholder',
  slidesMasterSetHandoutSetup: 'slides:master-set-handout-setup',
  slidesMasterEnter: 'slides:master-enter',
  slidesMasterOpen: 'slides:master-open',
  slidesMasterClose: 'slides:master-close',
  slidesMasterEditText: 'slides:master-edit-text',
  slidesMasterEditTransform: 'slides:master-edit-transform',
  slidesMasterEditFill: 'slides:master-edit-fill',
  slidesMasterEditStroke: 'slides:master-edit-stroke',
  slidesMasterDeleteElement: 'slides:master-delete-element',
  slidesMasterAddElement: 'slides:master-add-element',
  slidesMasterGuides: 'slides:master-guides',
  slidesMasterSetGuides: 'slides:master-set-guides',
  slidesInheritedGuides: 'slides:inherited-guides',
  slidesRenameObject: 'slides:rename-object',
  slidesSetObjectsLocked: 'slides:set-objects-locked',
  slidesMoveObject: 'slides:move-object',
  slidesEditGroupMember: 'slides:edit-group-member',
  slidesSetObjectOrder: 'slides:set-object-order',
  slidesDeleteSlide: 'slides:delete-slide',
  slidesDeleteSlides: 'slides:delete-slides',
  slidesDuplicateSlides: 'slides:duplicate-slides',
  slidesMoveSlides: 'slides:move-slides',
  slidesMoveSlide: 'slides:move-slide',
  slidesSetSlideLayout: 'slides:set-slide-layout',
  slidesFindReplace: 'slides:find-replace',
  slidesEditFill: 'slides:edit-fill',
  slidesEditStroke: 'slides:edit-stroke',
  slidesEditBackground: 'slides:edit-background',
  slidesEditImageFill: 'slides:edit-image-fill',
  slidesEditChart: 'slides:edit-chart',
  slidesChartColorSchemes: 'slides:chart-color-schemes',
  slidesGetChartData: 'slides:get-chart-data',
  slidesListReplaceableFonts: 'slides:list-replaceable-fonts',
  slidesReplaceFont: 'slides:replace-font',
  slidesPictureEffectSource: 'slides:picture-effect-source',
  slidesEditTableCell: 'slides:edit-table-cell',
  slidesTableMerge: 'slides:table-merge',
  slidesTableStructure: 'slides:table-structure',
  slidesSetTableRowHeight: 'slides:set-table-row-height',
  slidesAddTable: 'slides:add-table',
  slidesDistributeTable: 'slides:distribute-table',
  slidesIsDirty: 'slides:is-dirty',
  slidesUndo: 'slides:undo',
  slidesRedo: 'slides:redo',
  slidesHistoryBatchBegin: 'slides:history-batch-begin',
  slidesHistoryBatchEnd: 'slides:history-batch-end',
  slidesAiSnapshotRestore: 'slides:ai-snapshot-restore',
  slidesApplyTxn: 'slides:apply-txn',
  slidesEditText: 'slides:edit-text',
  slidesSetTextBodyProps: 'slides:set-text-body-props',
  slidesSave: 'slides:save',
  slidesSaveAs: 'slides:save-as',
  slidesSaveAsTemplate: 'slides:save-as-template',
  slidesListTemplates: 'slides:list-templates',
  slidesNewFromTemplate: 'slides:new-from-template',
  slidesCopyElements: 'slides:copy-elements',
  slidesCopyElementsImage: 'slides:copy-elements-image',
  slidesPasteElements: 'slides:paste-elements',
  slidesDuplicateElements: 'slides:duplicate-elements',
  slidesCopySlides: 'slides:copy-slides',
  slidesHasSlideClipboard: 'slides:has-slide-clipboard',
  slidesReusePick: 'slides:reuse-pick',
  slidesReuseInsert: 'slides:reuse-insert',
  slidesReuseClose: 'slides:reuse-close',
  slidesPasteSlide: 'slides:paste-slide',
  slidesRepasteSlide: 'slides:repaste-slide',
  slidesClipboardContents: 'slides:clipboard-contents',
  slidesClipboardExternal: 'slides:clipboard-external',
  slidesClipboardProbe: 'slides:clipboard-probe',
  slidesCreateDocument: 'slides:create-document',
  windowsDetachedCount: 'win:detached-count',
  userDisplayName: 'user:display-name',
  zoteroAvailable: 'zotero:available',
  zoteroCommand: 'zotero:command',
  zoteroRespond: 'zotero:respond',
  zoteroLocalSearch: 'zotero:local-search',
  zoteroLocalCollections: 'zotero:local-collections',
  zoteroLocalCollectionItems: 'zotero:local-collection-items',
  zoteroLocalCiteData: 'zotero:local-cite-data',
  workbookSelect: 'workbook:select',
  workbookSelectForMerge: 'workbook:select-for-merge',
  workbookOpenForMerge: 'workbook:open-for-merge',
  workbookCancelImport: 'workbook:cancel-import',
  workbookOpenEncrypted: 'workbook:open-encrypted',
  workbookUpdatePassword: 'workbook:update-password',
  workbookReopen: 'workbook:reopen',
  workbookReadRange: 'workbook:read-range',
  workbookReadFormulas: 'workbook:read-formulas',
  workbookFilterRows: 'workbook:filter-rows',
  workbookFindCells: 'workbook:find-cells',
  workbookReadRowOutline: 'workbook:read-row-outline',
  workbookReadMedia: 'workbook:read-media',
  workbookReadPivotDefinition: 'workbook:read-pivot-definition',
  workbookReadSlicerState: 'workbook:read-slicer-state',
  workbookReadRedactions: 'workbook:read-redactions',
  workbookReadQueries: 'workbook:read-queries',
  workbookRecalc: 'workbook:recalc',
  workbookListExternalLinks: 'workbook:list-external-links',
  workbookUpdateExternalLinks: 'workbook:update-external-links',
  workbookReadExternalLinkUsage: 'workbook:read-external-link-usage',
  workbookListConnections: 'workbook:list-connections',
  workbookRefreshConnection: 'workbook:refresh-connection',
  workbookSelectExternalLinkSource: 'workbook:select-external-link-source',
  workbookListTabs: 'workbook:list-tabs',
  workbookPickArm: 'workbook:pick-arm',
  workbookPickSelect: 'workbook:pick-select',
  workbookPickCancel: 'workbook:pick-cancel',
  workbookAutoRename: 'workbook:auto-rename',
  shellRevealLinkSource: 'shell:reveal-link-source',
  shellReadLocalImage: 'shell:read-local-image',
  sheetsCaptureScreenSources: 'sheets:capture-screen-sources',
  sheetsCaptureScreenSource: 'sheets:capture-screen-source',
  workbookSaveEditsBegin: 'workbook:save-edits-begin',
  workbookSaveEditsChunk: 'workbook:save-edits-chunk',
  workbookSaveEditsAbort: 'workbook:save-edits-abort',
  workbookWriteRecovery: 'workbook:write-recovery',
  workbookExportCsv: 'workbook:export-csv',
  workbookExportPdf: 'workbook:export-pdf',
  workbookClose: 'workbook:close',
  workbookSave: 'workbook:save',
  workbookCreateDocument: 'workbook:create-document',
  workbookCsvSaveConfirm: 'workbook:csv-save-confirm',
  sheetsGetNumberLocale: 'sheets:get-number-locale',
} as const

export const AI_PROVIDER_METHODS = [
  API_METHODS.aiGetSettings,
  API_METHODS.aiGskStatus,
  API_METHODS.aiGskLogin,
  API_METHODS.aiSetSettings,
  API_METHODS.aiCodexModels,
  API_METHODS.aiCustomModels,
  API_METHODS.aiStream,
  API_METHODS.aiStreamCancel,
  API_METHODS.aiWebSearch,
  API_METHODS.aiImageSearch,
  API_METHODS.aiSearchTest,
  API_METHODS.aiMediaTest,
  API_METHODS.aiChat,
] as const

export interface ApiContract
  extends MarkdownRpcContract, HtmlRpcContract, IntegrationsRpcContract, UserSkillsRpcContract {
  'app:get-language': { params: void; result: string }
  'settings:read': { params: void; result: SettingsSnapshot }
  'settings:write': { params: SettingsPatch; result: SettingsSnapshot }

  'kb:list': { params: void; result: KbFile[] }
  'kb:search': {
    params: { q?: unknown; limit?: unknown } | undefined
    result: KbSearchHit[]
  }
  'kb:grant-mention': { params: string; result: boolean }
  'kb:read': {
    params: { path?: unknown; offset?: unknown } | undefined
    result: KbReadPage
  }
  'kb:create-document': { params: KbCreateRequest; result: { path: string } }
  'kb:cli-context': { params: string | undefined; result: unknown }
  'kb:run-cli': { params: unknown; result: unknown }

  'conversion:run': { params: ConversionRunRequest; result: ConversionResult }
  'conversion:info': { params: ConversionInfoRequest; result: ConversionResult }

  'project:resolveChat': ProjectMethod<'resolveChat'>
  'project:appendChat': ProjectMethod<'appendChat'>
  'project:loadChat': ProjectMethod<'loadChat'>
  'project:rebindChat': ProjectMethod<'rebindChat'>
  'project:listChats': ProjectMethod<'listChats'>
  'project:deleteChat': ProjectMethod<'deleteChat'>

  'ai:get-settings': { params: void; result: unknown }
  'ai:gsk-status': { params: unknown; result: unknown }
  'ai:gsk-login': { params: void; result: void }
  'ai:set-settings': { params: unknown; result: void }
  'ai:codex-models': { params: unknown; result: unknown }
  'ai:custom-models': { params: unknown; result: unknown }
  'ai:stream': { params: unknown; result: void }
  'ai:stream-cancel': { params: unknown; result: void }
  'ai:web-search': { params: unknown; result: unknown }
  'ai:image-search': { params: unknown; result: unknown }
  'ai:search-test': { params: unknown; result: unknown }
  'ai:media-test': { params: unknown; result: unknown }
  'ai:chat': { params: unknown; result: unknown }
  'ai:save-sidecar': { params: unknown; result: { ok: boolean } }
  'ai:load-sidecar': { params: void; result: unknown }
  'ai:save-style-template': { params: [string, unknown]; result: { ok: boolean; error?: string } }
  'ai:list-style-templates': {
    params: void
    result: Array<{ name: string; topic: string; createdAt: string }>
  }
  'ai:load-style-template': { params: string; result: unknown }
  'docs:recent': { params: void; result: string[] }
  'slides:recent': { params: void; result: string[] }
  'docs:consume-pending-open': { params: void; result: unknown }
  'docs:open-result-tab': { params: Uint8Array; result: void }
  'docs:confirm-document-replace': { params: void; result: boolean }
  'docs:close-check-result': {
    params: { dirty: boolean; autoSave: boolean; filePath?: string | null }
    result: void
  }
  'docs:close-save-result': { params: boolean; result: void }
  'docs:consume-new-blank': { params: void; result: boolean }
  'docs:consume-ai-doc-content': { params: void; result: unknown }
  'docs:consume-headless-export': { params: void; result: unknown }
  'docs:open-decrypt': { params: [string, string]; result: unknown }
  'docs:open': { params: void; result: unknown }
  'docs:open-path': { params: string; result: unknown }
  'docs:file-info': { params: void; result: unknown }
  'docs:list-themes': { params: void; result: Array<{ name: string; xml: string }> }
  'docs:save-theme': { params: [string, string]; result: unknown }
  'docs:delete-theme': { params: string; result: boolean }
  'docs:pick-theme': { params: void; result: unknown }
  'docs:list-templates': { params: void; result: Array<{ name: string; thumbnail?: string }> }
  'docs:save-template': {
    params: [string, ArrayBuffer | Uint8Array, unknown?, (ArrayBuffer | Uint8Array)?]
    result: { ok: boolean; path?: string; error?: string }
  }
  'docs:open-template': { params: string | void; result: unknown }
  'docs:open-template-decrypt': { params: string; result: unknown }
  'docs:create-document': {
    params: unknown
    result: { ok: boolean; path?: string; error?: string }
  }
  'docs:altchunk-html-to-docx': { params: string; result: Uint8Array | null }
  'docs:print-pdf-buffer': {
    params: [number, number, number?, string?]
    result: { ok: boolean; base64?: string; error?: string }
  }
  'docs:export-pdf': {
    params: [string, number, number, string?, number?, unknown?, string?]
    result: { ok: boolean; path?: string; error?: string }
  }
  'docs:save-merged-pdf': {
    params: [string, string[], string?, unknown?]
    result: { ok: boolean; path?: string; error?: string }
  }
  'docs:pick-export-images-target': {
    params: void
    result: { dir: string; pdfPath: string } | null
  }
  'docs:take-export-pdf': {
    params: string
    result: { ok: boolean; base64?: string; error?: string }
  }
  'docs:write-export-image': {
    params: [string, string, string]
    result: { ok: boolean; path?: string; error?: string }
  }
  'docs:pick-docx': { params: void; result: unknown }
  'docs:pick-link-file': {
    params: boolean | void
    result: { url: string; name: string; path: string } | null
  }
  'docs:organizer-open': { params: void; result: unknown }
  'docs:organizer-save': {
    params: [string, ArrayBuffer | Uint8Array]
    result: { ok: boolean; error?: string }
  }
  'docs:export-html': {
    params: [string, string, string?]
    result: { ok: boolean; path?: string; error?: string }
  }
  'docs:export-markdown': {
    params: [string, string, Array<{ name: string; src: string }>, string?]
    result: { ok: boolean; path?: string; error?: string; imagesDropped?: number }
  }
  'docs:key-overrides': { params: void; result: Record<string, string[]> }
  'docs:set-key-overrides': { params: unknown; result: Record<string, string[]> }
  'docs:rename-doc': { params: unknown; result: unknown }
  'docs:move-doc': { params: void; result: unknown }
  'docs:merge-data-source': { params: void; result: unknown }
  'docs:merge-output': { params: unknown; result: unknown }
  'docs:pick-image': { params: void; result: unknown }
  'files:pick': { params: void; result: AttachmentAddResult | null }
  'files:add': { params: string[]; result: AttachmentAddResult }
  'files:read': { params: [string, number, number]; result: AttachmentReadResult }
  'files:read-image': { params: string; result: AttachmentImageResult }
  'files:add-pasted-image': { params: [unknown, unknown]; result: AttachmentAddResult }
  'docs:read-link-source': { params: unknown; result: unknown }
  'docs:link-source-offer': { params: string | null; result: void }
  'docs:link-source-marked': { params: [string, string | null]; result: void }
  'docs:link-source-claim': {
    params: [string, boolean]
    result: { path: string; bookmark?: string } | null
  }
  'docs:open-link-source': { params: string; result: boolean }
  'docs:save-image-as': { params: string; result: { ok: boolean; path?: string; error?: string } }
  'docs:analyze-media': { params: unknown; result: unknown }
  'docs:ai-generate-image': { params: unknown; result: unknown }
  'ai:fetch-image': { params: string; result: unknown }
  'ai:generate-image': { params: unknown; result: unknown }
  'ai:analyze-media': { params: unknown; result: unknown }
  'ai:insert-image-url': { params: unknown; result: unknown }
  'ai:replace-picture-url': { params: unknown; result: unknown }
  'ai:log-run-failure': { params: unknown; result: void }
  'sheets:ai-generate-image': { params: unknown; result: unknown }
  'sheets:files-pick': { params: void; result: AttachmentAddResult | null }
  'sheets:files-add': { params: string[]; result: AttachmentAddResult }
  'sheets:files-read': { params: [string, number, number]; result: AttachmentReadResult }
  'sheets:files-read-image': { params: string; result: AttachmentImageResult }
  'sheets:files-add-pasted-image': { params: [unknown, unknown]; result: AttachmentAddResult }
  'docs:save-to': { params: [string, Uint8Array, boolean]; result: unknown }
  'docs:font-metrics': { params: unknown; result: unknown }
  'docs:font-aliases': { params: unknown; result: unknown }
  'docs:system-locale': { params: void; result: string }
  'docs:set-password': { params: [string | null, string | null]; result: unknown }
  'docs:password-intent-revision': { params: void; result: number }
  'docs:discard-password-intents': { params: number; result: { ok: boolean } }
  'docs:save': { params: [string, Uint8Array, boolean?]; result: unknown }
  'docs:save-as': { params: [string, Uint8Array, (string | null)?]; result: unknown }
  'docs:save-new': { params: [string, Uint8Array]; result: unknown }
  'docs:write-recovery': { params: [string, Uint8Array]; result: unknown }
  'sheets:consume-new-blank': { params: void; result: boolean }
  'sheets:has-queued-workbook': { params: void; result: boolean }
  'sheets:consume-headless-export': { params: void; result: string | null }
  'sheets:is-headless-export': { params: void; result: boolean }
  'slides:consume-headless-export': { params: void; result: string | null }
  'slides:consume-pending-open': { params: number; result: unknown }
  'slides:open': { params: number; result: unknown }
  'slides:open-path': { params: [string, number]; result: unknown }
  'slides:new-blank': { params: [number, { cx: number; cy: number }?, unknown?]; result: unknown }
  'slides:add-element': { params: unknown; result: unknown }
  'slides:add-image-bytes': { params: unknown; result: unknown }
  'slides:pick-picture-file': { params: void; result: unknown }
  'slides:pick-object-file': {
    params: void
    result: { blocked: true } | { token: string; name: string; ext: string } | null
  }
  'slides:private-font-faces': { params: void; result: SlidesPrivateFontFace[] }
  'slides:private-font-data': { params: string; result: ArrayBuffer | null }
  'slides:font-catalog': { params: void; result: SlidesFontCatalogEntry[] }
  'slides:font-download': { params: string; result: { ok: boolean; error?: string } }
  'slides:font-install-local': { params: void; result: { families: string[] } }
  'slides:font-missing': { params: void; result: string[] }
  'slides:insert-object': {
    params: InsertObjectOp
    result: { slide: unknown; slideIndex: number; sourceId: string; asContent: boolean } | null
  }
  'slides:open-object': { params: [number, string, ActionFileLabels]; result: boolean }
  'slides:open-action-file': { params: [string, ActionFileLabels]; result: boolean }
  'slides:open-linked-deck': {
    params: [LinkedDeckRef, ActionFileLabels]
    result: LinkedDeck | null
  }
  'slides:activate-linked-deck': { params: void; result: boolean }
  'slides:keep-linked-deck-ink': { params: ShowInkOp; result: 'kept' | 'discarded' | 'cancel' }
  'slides:linked-deck-slides': { params: void; result: unknown[] | null }
  'slides:close-linked-deck': { params: boolean | void; result: void }
  'slides:insert-image': { params: [number, number]; result: unknown }
  'slides:pick-model3d': { params: void; result: unknown }
  'slides:insert-media': { params: [number, 'video' | 'audio', number]; result: unknown }
  'slides:add-media-bytes': { params: unknown; result: unknown }
  'slides:pick-sound-file': { params: string; result: unknown }
  'slides:pick-action-file': {
    params: [string, { title: string; filter: string }]
    result: unknown
  }
  'slides:local-page-generate': { params: unknown; result: unknown }
  'slides:local-page-draft': { params: unknown; result: unknown }
  'slides:land-generated-pages': { params: unknown; result: unknown }
  'whiteboard:load': { params: void; result: unknown }
  'whiteboard:update': { params: [unknown, number]; result: void }
  'whiteboard:save': { params: boolean | undefined; result: boolean }
  'whiteboard:auto-save': { params: void; result: boolean }
  'whiteboard:export-pdf': { params: [string, number, number]; result: Uint8Array }
  'whiteboard:export-visio': { params: string[] | undefined; result: Uint8Array }
  'whiteboard:copy-objects': { params: [unknown, unknown]; result: void }
  'whiteboard:copied-objects': { params: void; result: unknown }
  'whiteboard:copy-picture': { params: [string, number, number]; result: void }
  'whiteboard:open-link': { params: string; result: void }
  'whiteboard:insert-picture': {params: [target:'docs'|'slides',dataUrl:string,width:number,height:number];result:void}
  'whiteboard:ops-applied': {params: [id:string,result:{
    applied:Array<{index:number;op:string;ids:string[]}>
    rejected:Array<{index:number;op?:string;reason:'invalid'|'missing'|'locked'|'unsupported'|'limit'}>
  }];result:void}
  'pdf:consume-pending': { params: void; result: string | null }
  'pdf:read-file': { params: string; result: Uint8Array }
  'pdf:convert-office-bytes': { params: PdfOfficeConvertRequest; result: PdfOfficeConvertResult }
  'pdf:convert-office': {
    params: PdfOfficeRunRequest | PdfOfficeFormat
    result: PdfOfficeRunResult
  }
  'pdf:cancel-office-conversion': { params: string; result: void }
  'pdf:read-file-chunk': {
    params: [string, number, number]
    result: { data: Uint8Array; fileSize: number; mtimeMs: number }
  }
  'pdf:decrypt': { params: [Uint8Array, string]; result: unknown }
  'pdf:check-password': { params: [string, string]; result: unknown }
  'pdf:file-has-xfa-marker': { params: string; result: boolean }
  'pdf:save': { params: unknown; result: unknown }
  'pdf:request-save-as': { params: string; result: boolean }
  'pdf:request-redaction-copy': { params: string; result: boolean }
  'pdf:save-as-result': { params: boolean; result: void }
  'pdf:dirty-changed': { params: boolean; result: void }
  'pdf:is-untitled': { params: string; result: boolean }
  'pdf:auto-rename': { params: [string, string]; result: unknown }
  'pdf:list-page-images': { params: string; result: unknown }
  'pdf:list-static-form-fills': { params: string; result: unknown }
  'pdf:survey-pages': { params: string; result: unknown }
  'pdf:page-image-png': { params: unknown; result: unknown }
  'pdf:page-preview-png': { params: unknown; result: unknown }
  'pdf:validate-text-edits': { params: unknown; result: unknown }
  'pdf:list-edit-fonts': { params: void; result: string[] }
  'pdf:list-font-families': { params: void; result: string[] }
  'pdf:can-draw-text': { params: [string, string, boolean, boolean]; result: boolean }
  'pdf:extract-pages': { params: Pdf.ExtractPagesRequest; result: Pdf.ExtractPagesResult }
  'pdf:insert-pdf': { params: Pdf.InsertPdfRequest; result: Pdf.InsertPdfResult }
  'pdf:reduce-file-size': { params: string; result: unknown }
  'pdf:insert-blank-page': { params: Pdf.InsertBlankPageRequest; result: Pdf.InsertBlankPageResult }
  'pdf:split-pdf': { params: Pdf.SplitPdfRequest; result: Pdf.SplitPdfResult }
  'pdf:merge-pdf': { params: Pdf.MergePdfRequest; result: Pdf.MergePdfResult }
  'pdf:merge-pages': { params: Pdf.MergePagesRequest; result: Pdf.MergePagesResult }
  'pdf:replace-pages': { params: Pdf.ReplacePagesRequest; result: Pdf.ReplacePagesResult }
  'pdf:restore-file': { params: Pdf.RestoreFileRequest; result: Pdf.RestoreFileResult }
  'pdf:snapshot-file': { params: string; result: Pdf.SnapshotFileResult }
  'pdf:drop-snapshots': { params: string[]; result: void }
  'pdf:set-page-size': { params: Pdf.SetPageSizeRequest; result: Pdf.SetPageSizeResult }
  'pdf:split-pages': { params: Pdf.SplitPagesRequest; result: Pdf.SplitPagesResult }
  'pdf:crop-pages': { params: Pdf.CropPagesRequest; result: Pdf.CropPagesResult }
  'pdf:export-images': { params: Pdf.ExportImagesRequest; result: Pdf.ExportImagesResult }
  'pdf:create-document': { params: unknown; result: unknown }
  'pdf:generate-image': { params: unknown; result: unknown }
  'pdf:get-username': { params: void; result: string }
  'pdf:get-default-zoom': { params: void; result: unknown }
  'pdf:pick-attachment-file': { params: void; result: unknown }
  'pdf:export-attachment': { params: [string, string, string]; result: unknown }
  'pdf:collect-garbage': { params: void; result: void }
  'pdf:ocr-page': { params: string; result: unknown }
  'pdf:compare-read-pdf': { params: void; result: unknown }
  'pdf:compare-read-open': { params: [string, string?]; result: unknown }
  'pdf:list-digital-signatures': { params: string; result: unknown }
  'pdf:pick-certificate': {params: void;result:{certId:string; fileName:string}|null}
  'pdf:list-system-certificates': {params:string|undefined;result:Pdf.ListSystemCertificatesResult}
  'pdf:inspect-certificate': {params:[string,string,string?];result:Pdf.InspectCertificateResult}
  'pdf:release-certificate': {params:string;result:void}
  'pdf:sign-with-certificate': {params: Pdf.SignWithCertificateRequest;result:Pdf.SignWithCertificateResult}
  'pdf:list-signatures': { params: void; result: unknown }
  'pdf:add-signature': { params: unknown; result: unknown }
  'pdf:remove-signature': { params: string; result: unknown }
  'pdf:save-imposed-pdf': { params: unknown; result: unknown }
  'pdf:paper-sizes': {
    params: string
    result: {
      sizes: Array<{ name: string; label: string; width: number; height: number }>
      defaultName?: string
    }
  }
  'pdf:impose-print': {
    params: unknown
    result: { ok: true; path: string } | { ok: false; error: string }
  }
  'pdf:release-print-sheets': { params: string; result: void }
  'shell:open-external': { params: string; result: void }
  'docs:prepare-image-copy': {
    params: unknown
    result: { dataBase64: string; mime: string; html: string } | null
  }
  'docs:copy-image-to-clipboard': { params: unknown; result: boolean }
  'docs:spell-ignore-word': { params: string; result: boolean }
  'slides:set-spell-languages': { params: string[] | null; result: void }
  'docs:spell-reset-ignored': { params: void; result: void }
  'docs:spell-add-word': { params: string; result: boolean }
  'docs:spell-replace': { params: string; result: void }
  'docs:spell-languages': { params: void; result: { active: string[]; available: string[] } }
  'docs:spell-set-languages': {
    params: string[]
    result: { active: string[]; available: string[] }
  }
  'slides:import-outline': { params: unknown; result: unknown }
  'slides:pick-export-dir': { params: void; result: string | null }
  'slides:export-images': { params: unknown; result: unknown }
  'slides:pick-export-pdf-path': { params: string; result: string | null }
  'slides:export-pdf': { params: SlidesPdfExportRequest; result: SlidesPdfExportResult }
  'slides:pick-export-video-path': { params: string; result: string | null }
  'slides:save-picture': { params: unknown; result: unknown }
  'slides:video-file-open': { params: string; result: number }
  'slides:video-file-write': { params: unknown; result: void }
  'slides:video-file-close': { params: [number, boolean]; result: void }
  'slides:files-pick': { params: void; result: unknown }
  'slides:files-add': { params: string[]; result: unknown }
  'slides:files-add-pasted-image': { params: [unknown, unknown]; result: unknown }
  'slides:files-read': { params: [string, number, number]; result: unknown }
  'slides:files-read-image': { params: string; result: unknown }
  'slides:copy-elements': { params: unknown; result: number }
  'slides:copy-elements-image': { params: [string, string]; result: boolean }
  'slides:paste-elements': { params: unknown; result: unknown }
  'slides:duplicate-elements': { params: unknown; result: unknown }
  'slides:copy-slides': { params: unknown; result: boolean }
  'slides:has-slide-clipboard': { params: void; result: boolean }
  'slides:reuse-pick': { params: number; result: unknown }
  'slides:reuse-insert': { params: unknown; result: unknown }
  'slides:reuse-close': { params: void; result: void }
  'slides:paste-slide': { params: unknown; result: unknown }
  'slides:repaste-slide': { params: unknown; result: unknown }
  'slides:clipboard-contents': { params: void; result: unknown }
  'slides:clipboard-external': { params: unknown; result: unknown }
  'slides:add-ink': { params: unknown; result: unknown }
  'slides:replace-ink': { params: unknown; result: unknown }
  'slides:add-ink-to-slides': { params: unknown; result: unknown }
  'slides:delete-ink': { params: unknown; result: unknown }
  'slides:add-chart': { params: unknown; result: unknown }
  'slides:add-smartart': { params: unknown; result: unknown }
  'slides:add-model3d': { params: unknown; result: unknown }
  'slides:replace-picture-bytes': { params: unknown; result: unknown }
  'slides:edit-picture-opacity': { params: unknown; result: unknown }
  'slides:edit-picture-src-rect': { params: unknown; result: unknown }
  'slides:edit-picture-src-rects': { params: unknown; result: unknown }
  'slides:edit-table-style': { params: unknown; result: unknown }
  'slides:format-picture': { params: unknown; result: unknown }
  'slides:compress-pictures': { params: unknown; result: unknown }
  'slides:image-thumbs': { params: string[]; result: ({ base64: string; mime: string } | null)[] }
  'slides:add-blank-slide': { params: unknown; result: unknown }
  'slides:add-slide': { params: unknown; result: unknown }
  'slides:add-slide-with-layout': { params: unknown; result: unknown }
  'slides:get-render-slides': { params: void; result: unknown }
  'slides:get-layouts': { params: void; result: unknown }
  'slides:get-transition-info': { params: [number, boolean?]; result: unknown }
  'slides:get-transition': { params: number; result: unknown }
  'slides:get-animations': { params: number | [number, boolean?]; result: AnimationItem[] }
  'slides:get-custom-shows': { params: void; result: unknown }
  'slides:get-sections': { params: void; result: unknown }
  'slides:get-shape-keys': { params: number | [number, boolean?]; result: ShapeKey[] }
  'slides:get-notes': { params: number; result: string }
  'slides:get-notes-equations': { params: number; result: unknown[] }
  'slides:get-comments': { params: number; result: unknown[] }
  'slides:get-slide-size': { params: void; result: unknown }
  'slides:set-slide-size': { params: unknown; result: boolean }
  'slides:get-view-settings': { params: void; result: unknown }
  'slides:set-view-settings': { params: unknown; result: boolean }
  'slides:get-show-setup': { params: void; result: unknown }
  'slides:set-show-setup': { params: unknown; result: boolean }
  'slides:set-notes': { params: unknown; result: boolean }
  'slides:set-transition': { params: unknown; result: boolean }
  'slides:set-transition-options': { params: unknown; result: boolean }
  'slides:set-animations': { params: SetAnimationsOp; result: boolean }
  'slides:set-sections': { params: unknown[]; result: unknown[] | null }
  'slides:add-section': { params: unknown; result: unknown }
  'slides:rename-section': { params: unknown; result: unknown }
  'slides:remove-section': { params: unknown; result: unknown }
  'slides:remove-section-slides': { params: unknown; result: unknown }
  'slides:move-section': { params: unknown; result: unknown }
  'slides:add-comment': { params: unknown; result: unknown }
  'slides:delete-comment': { params: unknown; result: unknown }
  'slides:set-custom-shows': { params: unknown[]; result: boolean }
  'slides:delete-element': { params: unknown; result: unknown }
  'slides:delete-elements': { params: unknown; result: unknown }
  'slides:set-element-font': { params: unknown; result: unknown }
  'slides:set-element-paragraph-format': { params: unknown; result: unknown }
  'slides:edit-transform': { params: unknown; result: unknown }
  'slides:edit-transform-multi': { params: unknown; result: unknown }
  'slides:edit-connector-endpoints': { params: unknown; result: unknown }
  'slides:batch-edit-transform': { params: unknown; result: unknown }
  'slides:cancel-transform-preview': { params: unknown; result: unknown }
  'slides:set-hidden': { params: unknown; result: unknown }
  'slides:set-slides-hidden': { params: unknown; result: { order: string[]; slides: unknown[] } | null }
  'slides:reorder-element': { params: unknown; result: unknown }
  'slides:list-objects': { params: number; result: unknown[] }
  'slides:set-objects-hidden': { params: unknown; result: unknown }
  'slides:get-alt-text': { params: { slideIndex: number; sourceId: string }; result: string }
  'slides:set-alt-text': {
    params: { slideIndex: number; sourceId: string; text: string }
    result: { slide: unknown; sourceId: string } | null
  }
  'slides:change-shape': { params: unknown; result: unknown }
  'slides:set-shape-adjust': { params: unknown; result: unknown }
  'slides:set-shape-geometry': { params: unknown; result: unknown }
  'slides:flip-elements': { params: unknown; result: unknown }
  'slides:apply-edit-script': { params: unknown; result: unknown }
  'slides:set-text-anchor': { params: unknown; result: unknown }
  'slides:set-table-cell-anchor': { params: unknown; result: unknown }
  'slides:set-table-cell-margins': { params: unknown; result: unknown }
  'slides:set-table-cell-vert': { params: unknown; result: unknown }
  'slides:set-table-col-width': { params: unknown; result: unknown }
  'slides:group-elements': { params: unknown; result: unknown }
  'slides:ungroup-element': { params: unknown; result: unknown }
  'slides:merge-shapes': { params: unknown; result: unknown }
  'slides:convert-to-smartart': { params: unknown; result: unknown }
  'slides:smartart-edit': { params: unknown; result: unknown }
  'slides:set-link': { params: unknown; result: unknown }
  'slides:get-link': { params: unknown; result: unknown }
  'slides:get-slide-links': { params: number; result: unknown[] }
  'slides:get-run-links': { params: number; result: unknown[] }
  'slides:get-actions': { params: unknown; result: unknown }
  'slides:get-slide-actions': { params: number; result: unknown[] }
  'slides:set-actions': { params: unknown; result: unknown }
  'slides:rename-file': { params: unknown; result: unknown }
  'slides:move-file': { params: void; result: unknown }
  'slides:apply-header-footer': { params: unknown; result: unknown }
  'slides:equation-latex': { params: unknown; result: string | null }
  'slides:insert-equation': { params: unknown; result: unknown }
  'slides:set-effects': { params: unknown; result: unknown }
  'slides:set-text-effects': { params: unknown; result: unknown }
  'slides:reroute-connectors': { params: unknown; result: unknown }
  'slides:apply-transition-to-all': { params: number; result: boolean }
  'slides:set-advance-times': { params: unknown; result: boolean }
  'slides:set-transition-sound': { params: unknown; result: boolean }
  'slides:get-transition-sound-url': { params: number; result: string | null }
  'slides:save-recording': { params: unknown; result: unknown }
  'slides:clear-narration': { params: number[]; result: unknown }
  'slides:get-properties': { params: void; result: unknown }
  'slides:apply-theme': { params: unknown; result: unknown }
  'slides:set-theme-colors': { params: unknown; result: unknown }
  'slides:set-properties': { params: unknown; result: boolean }
  'slides:get-read-only': { params: void; result: unknown }
  'slides:set-read-only': { params: boolean; result: void }
  'slides:set-read-only-recommended': { params: boolean; result: boolean }
  'slides:get-page-header-footer': { params: void; result: unknown }
  'slides:get-header-footer': { params: number; result: unknown }
  'slides:apply-page-header-footer': { params: unknown; result: boolean }
  'slides:get-show-timing': { params: number; result: unknown }
  'slides:get-effect-sound-url': { params: unknown; result: string | null }
  'slides:get-action-sound-url': { params: unknown; result: string | null }
  'slides:media-data': { params: unknown; result: unknown }
  'slides:model3d-data': { params: unknown; result: Uint8Array | null }
  'slides:set-model3d-view': { params: unknown; result: unknown }
  'slides:notes-page-texts': { params: number[]; result: unknown[][] }
  'slides:handout-page-texts': { params: number; result: unknown }
  'slides:handout-setup': { params: void; result: unknown }
  'slides:notes-page-frames': { params: void; result: unknown }
  'slides:master-set-placeholder': { params: unknown; result: unknown }
  'slides:master-set-handout-setup': { params: unknown; result: unknown }
  'slides:master-enter': { params: unknown; result: unknown }
  'slides:master-open': { params: string; result: unknown }
  'slides:master-close': { params: void; result: unknown }
  'slides:master-edit-text': { params: unknown; result: unknown }
  'slides:master-edit-transform': { params: unknown; result: unknown }
  'slides:master-edit-fill': { params: unknown; result: unknown }
  'slides:master-edit-stroke': { params: unknown; result: unknown }
  'slides:master-delete-element': { params: unknown; result: unknown }
  'slides:master-add-element': { params: unknown; result: unknown }
  'slides:master-guides': { params: void; result: unknown[] }
  'slides:master-set-guides': { params: unknown[]; result: boolean }
  'slides:inherited-guides': { params: number | string; result: unknown }
  'slides:rename-object': { params: unknown; result: unknown }
  'slides:set-objects-locked': { params: unknown; result: unknown }
  'slides:move-object': { params: unknown; result: unknown }
  'slides:edit-group-member': { params: unknown; result: unknown }
  'slides:set-object-order': { params: unknown; result: unknown }
  'slides:delete-slide': { params: number; result: unknown }
  'slides:delete-slides': { params: unknown; result: unknown }
  'slides:duplicate-slides': { params: unknown; result: unknown }
  'slides:move-slides': { params: unknown; result: unknown }
  'slides:move-slide': { params: unknown; result: unknown }
  'slides:set-slide-layout': { params: unknown; result: unknown }
  'slides:find-replace': { params: unknown; result: unknown }
  'slides:edit-fill': { params: unknown; result: unknown }
  'slides:edit-stroke': { params: unknown; result: unknown }
  'slides:edit-background': { params: unknown; result: unknown }
  'slides:edit-image-fill': { params: unknown; result: unknown }
  'slides:edit-chart': { params: unknown; result: unknown }
  'slides:chart-color-schemes': { params: void; result: unknown[] | null }
  'slides:get-chart-data': { params: unknown; result: unknown }
  'slides:list-replaceable-fonts': { params: void; result: string[] }
  'slides:replace-font': { params: unknown; result: unknown }
  'slides:picture-effect-source': { params: unknown; result: unknown }
  'slides:edit-table-cell': { params: unknown; result: unknown }
  'slides:table-merge': { params: unknown; result: unknown }
  'slides:table-structure': { params: unknown; result: unknown }
  'slides:set-table-row-height': { params: unknown; result: unknown }
  'slides:add-table': { params: unknown; result: unknown }
  'slides:distribute-table': { params: unknown; result: unknown }
  'slides:is-dirty': { params: void; result: boolean }
  'slides:undo': { params: void; result: unknown }
  'slides:redo': { params: void; result: unknown }
  'slides:history-batch-begin': { params: void; result: boolean }
  'slides:history-batch-end': { params: void; result: number | null }
  'slides:ai-snapshot-restore': { params: number; result: unknown }
  'slides:apply-txn': { params: SlidesTransaction; result: SlidesTransactionResult }
  'slides:edit-text': { params: unknown; result: unknown }
  'slides:set-text-body-props': { params: unknown; result: unknown }
  'slides:save': { params: void; result: unknown }
  'slides:save-as': { params: string; result: unknown }
  'slides:save-as-template': { params: unknown; result: unknown }
  'slides:list-templates': { params: void; result: unknown[] }
  'slides:new-from-template': { params: unknown; result: unknown }
  'slides:get-theme-colors': { params: void; result: unknown }
  'slides:get-theme-palette': { params: number; result: unknown }
  'slides:clipboard-probe': { params: void; result: boolean }
  'slides:create-document': { params: SlidesCreateDocumentRequest; result: CreateDocumentResult }
  'win:detached-count': { params: void; result: number }
  'user:display-name': { params: void; result: string }
  'zotero:available': { params: void; result: boolean }
  'zotero:command': { params: ZoteroCommand; result: ZoteroCommandResult }
  'zotero:respond': { params: ZoteroRendererResponse; result: void }
  'zotero:local-search': { params: string; result: ZoteroLocalResult<ZoteroLocalItem[]> }
  'zotero:local-collections': {
    params: void
    result: ZoteroLocalResult<ZoteroLocalCollection[]>
  }
  'zotero:local-collection-items': {
    params: [string | null, string, number]
    result: ZoteroLocalResult<ZoteroLocalItemPage>
  }
  'zotero:local-cite-data': {
    params: [string[], string]
    result: ZoteroLocalResult<ZoteroLocalCiteData[]>
  }
  'workbook:select': { params: void; result: unknown }
  'workbook:select-for-merge': { params: void; result: unknown }
  'workbook:open-for-merge': { params: string[]; result: unknown }
  'workbook:cancel-import': { params: void; result: void }
  'workbook:open-encrypted': { params: { path: string; password: string }; result: unknown }
  'workbook:update-password': {
    params: { sessionId: string; newPassword: string }
    result: { sha256: string; fileBytes: number; passwordProtected: true }
  }
  'workbook:reopen': { params: string; result: unknown }
  'workbook:read-range': { params: unknown; result: unknown }
  'workbook:read-formulas': { params: unknown; result: unknown }
  'workbook:filter-rows': { params: unknown; result: unknown }
  'workbook:find-cells': { params: unknown; result: unknown }
  'workbook:read-row-outline': { params: unknown; result: unknown }
  'workbook:read-media': { params: unknown; result: unknown }
  'workbook:read-pivot-definition': { params: unknown; result: unknown }
  'workbook:read-slicer-state': { params: unknown; result: unknown[] }
  'workbook:read-redactions': { params: unknown; result: unknown }
  'workbook:read-queries': { params: unknown; result: unknown[] }
  'workbook:recalc': { params: unknown; result: unknown }
  'workbook:list-external-links': { params: unknown; result: unknown }
  'workbook:update-external-links': { params: unknown; result: unknown }
  'workbook:read-external-link-usage': { params: unknown; result: unknown }
  'workbook:list-connections': { params: unknown; result: unknown }
  'workbook:refresh-connection': { params: unknown; result: unknown }
  'workbook:select-external-link-source': { params: void; result: string | null }
  'workbook:list-tabs': { params: void; result: {tabs:WorkbookTab[]} }
  'workbook:pick-arm': { params: {wcId:number}; result: {pickId:string} }
  'workbook:pick-select': { params: WorkbookPickSelection; result: void }
  'workbook:pick-cancel': { params: {pickId:string}; result: void }
  'workbook:auto-rename': {
    params: [sessionId: string, baseName: string]
    result: { renamed: boolean; name?: string }
  }
  'shell:reveal-link-source': { params: {sessionId:string;index:number}; result: void }
  'shell:read-local-image': { params: unknown; result: unknown }
  'sheets:capture-screen-sources': { params: void; result: unknown }
  'sheets:capture-screen-source': { params: unknown; result: unknown }
  'workbook:save-edits-begin': {
    params: { sessionId: string; transferId: string; total: number }
    result: void
  }
  'workbook:save-edits-chunk': {
    params: { sessionId: string; transferId: string; seq: number; editsJson: string }
    result: void
  }
  'workbook:save-edits-abort': { params: { sessionId: string; transferId: string }; result: void }
  'workbook:write-recovery': { params: unknown; result: { ok: boolean } }
  'workbook:export-csv': {
    params: {
      sessionId?: string
      fileName: string
      content: string
      hasFormulas: boolean
      activeSheetName?: string
      targetPath?: string
    }
    result: {
      canceled: boolean
      path?: string
      saveAsXlsxInstead?: boolean
    }
  }
  'workbook:export-pdf': {
    params: WorkbookPdfRequest
    result: WorkbookPdfResult
  }
  'workbook:close': { params: string; result: void }
  'workbook:save': { params: unknown; result: unknown }
  'workbook:create-document': {
    params: WorkbookCreateDocumentRequest
    result: CreateDocumentResult
  }
  'workbook:csv-save-confirm': { params: void; result: 'csv' | 'xlsx' | 'cancel' }
  'sheets:get-number-locale': { params: void; result: string }

  // ---- home / file library ----
  'home:recents': { params: unknown; result: RecentPage }
  'home:validate-open-path': { params: unknown; result: HomeOpenPathResult }
  'home:open-path': { params: string | [string, { page?: number }?]; result: 'missing' | 'refused' | void }
  'home:browse': { params: void; result: void }
  'home:new-doc': { params: NewFileOpts | void; result: void }
  'home:new-sheet': { params: NewFileOpts | void; result: void }
  'home:new-slide': { params: NewFileOpts | void; result: void }
  'home:new-markdown': { params: NewFileOpts | void; result: void }
  'home:new-html': { params: NewFileOpts | void; result: void }
  'home:new-whiteboard': { params: NewFileOpts | void; result: void }
  'home:new-pdf': { params: NewFileOpts | void; result: void }
  'home:starred': { params: unknown; result: RecentPage }
  'home:starred-groups': { params: void; result: string[] }
  'home:set-starred-group': { params: [unknown, unknown]; result: void }
  'home:stat-paths': { params: unknown; result: RecentEntry[] }
  'home:toggle-star': { params: unknown; result: void }
  'home:unstar-paths': { params: unknown; result: void }
  'home:star-folder-files': { params: unknown; result: number }
  'home:remove-recent': { params: unknown; result: void }
  'home:rename-file': { params: [unknown, unknown]; result: RenameResult }
  'home:duplicate-file': { params: unknown; result: void }
  'home:delete-files': { params: unknown; result: void }
  'home:open-trash': { params: void; result: void }
  'home:folder-roots': { params: void; result: FolderRoot[] }
  'home:folder-root-drop': { params: unknown; result: FolderRoot[] }
  'home:folder-root-remove': { params: unknown; result: void }
  'home:folder-list': { params: unknown; result: FolderListing }
  'home:folder-create': { params: [unknown, unknown]; result: RenameResult }
  'home:folder-rename': { params: [unknown, unknown]; result: RenameResult }
  'home:move-paths': { params: [unknown, unknown, unknown]; result: MoveResult }
  'home:folder-delete': { params: unknown; result: void }
  'home:get-default-save-dir': { params: void; result: string }
  'home:star-prompt-should-show': { params: void; result: StarPromptShow }
  'home:star-prompt-action': { params: unknown; result: void }
  'home:open-genteam': { params: void; result: void }
  'home:open-credit-usage': { params: void; result: void }
  'home:open-github-repo': { params: void; result: void }
  'home:open-cloud-project': { params: string; result: void }
  'home:cloud-projects-cached': { params: void; result: CloudProjectsSnapshot | null }
  'home:cloud-projects': { params: void; result: CloudProjectsSnapshot }
  'home:github-stars': { params: void; result: number | null }
  'home:get-app-version': { params: void; result: string }

  // ---- search ----
  'home:search-files': { params: unknown; result: FileSearchPage }
  'home:rerank-search': { params: unknown; result: FileSearchRerank | null }
  'home:get-file-search-settings': { params: void; result: FileSearchSettings }
  'home:set-file-search-settings': { params: unknown; result: FileSearchSettings }
  'home:test-file-search-rerank': { params: unknown; result: DecisionTestResult }

  // ---- preferences ----
  'home:get-language': { params: void; result: string }
  'home:set-language': { params: unknown; result: void }
  'home:get-update-channel': { params: void; result: string }
  'home:set-update-channel': { params: unknown; result: void }
  'home:get-auto-update-check': { params: void; result: boolean }
  'home:set-auto-update-check': { params: unknown; result: void }
  'home:get-silent-install-update': { params: void; result: boolean }
  'home:set-silent-install-update': { params: unknown; result: void }
  'home:onboarding-seen': { params: void; result: boolean }
  'home:set-onboarding-seen': { params: void; result: boolean }
  'home:get-theme': { params: void; result: string }
  'home:set-theme': { params: unknown; result: void }
  'app:get-theme': { params: void; result: string }
  'home:get-document-theme': { params: void; result: string }
  'home:set-document-theme': { params: unknown; result: void }
  'app:get-document-theme': { params: void; result: string }
  'app:get-measurement-unit': { params: void; result: unknown }
  'app:set-measurement-unit': { params: unknown; result: unknown }
  'home:get-author-name': { params: void; result: unknown }
  'home:set-author-name': { params: unknown; result: unknown }
  'app:get-author-name': { params: void; result: string }
  'home:get-legacy-import-prompt': { params: void; result: boolean }
  'home:set-legacy-import-prompt': { params: unknown; result: boolean }
  'home:get-pdf-default-zoom': { params: void; result: string }
  'home:set-pdf-default-zoom': { params: unknown; result: string }
  'home:get-auto-save-default': { params: void; result: unknown }
  'home:set-auto-save-default': { params: unknown; result: void }
  'app:get-auto-save-default': { params: void; result: unknown }
  'home:get-csv-import-limit': { params: void; result: number }
  'home:set-csv-import-limit': { params: unknown; result: void }
  'app:get-csv-import-limit': { params: void; result: number }
  'home:get-tab-sleep-enabled': { params: void; result: boolean }
  'home:set-tab-sleep-enabled': { params: unknown; result: void }
  'home:get-stay-on-home': { params: void; result: boolean }
  'home:set-stay-on-home': { params: unknown; result: void }
  'home:get-restore-last-session': { params: void; result: boolean }
  'home:set-restore-last-session': { params: unknown; result: void }
  'home:get-excluded-folders': { params: void; result: string[] }
  'home:set-excluded-folders': { params: unknown; result: string[] }
  'home:get-analytics-enabled': { params: void; result: boolean }
  'home:set-analytics-enabled': { params: unknown; result: boolean }
  'home:get-ai-panel-prefs': { params: void; result: unknown }
  'home:set-ai-panel-prefs': { params: unknown; result: unknown }
  'app:get-ai-panel-prefs': { params: void; result: unknown }
  'app:set-ai-panel-prefs': { params: unknown; result: unknown }
  'home:get-default-app-status': { params: void; result: DefaultAppStatus }
  'home:set-default-app': { params: void; result: DefaultAppStatus }
  'home:account-status': { params: void; result: AccountStatus }
  'home:account-login': { params: void; result: boolean }
  'home:account-login-open-url': { params: void; result: void }
  'home:account-logout': { params: void; result: void }
  'home:get-mcp-status': { params: void; result: McpStatus }
  'home:set-mcp-settings': { params: unknown; result: McpStatus }
  'home:get-mcp-logs': { params: void; result: string[] }
  'home:clear-mcp-logs': { params: void; result: void }
  'home:open-mcp-log-file': { params: void; result: void }
  'home:pick-excluded-folder': { params: void; result: string | null }
  'home:folder-root-add': { params: void; result: FolderRoot | null }
  'home:pick-default-save-dir': { params: void; result: string | null }
  'ai:suggest-file-name': { params: unknown; result: unknown }
}

export type ApiMethod = keyof ApiContract
export type ApiParams<M extends ApiMethod> = ApiContract[M]['params']
export type ApiResult<M extends ApiMethod> = ApiContract[M]['result']

export type ApiTransport = 'electron' | 'web' | 'http' | 'direct'

export interface ApiContext {
  transport: ApiTransport
  /** transport-specific caller identity (e.g. WebContents id) */
  senderId?: number
  /** stable caller identity for transports that span requests, such as HTTP RPC */
  sessionId?: string
  /** Host-issued export grant for one background editor connection. */
  headlessExport?: {
    readonly editor: 'docs' | 'sheets' | 'slides' | 'markdown' | 'html'
    readonly format: 'pdf' | 'html' | 'docx'
    readonly outputPath: string
    takeOutputPath(): string | null
  }
  printPdf?: (request: {
    widthTwips: number
    heightTwips: number
    scale?: number
  }) => Promise<Uint8Array>
  meta?: Record<string, unknown>
  /** push an event channel to the requesting tab/view (login progress etc.) */
  emit?: (channel: string, payload: unknown) => void
  /** broadcast state changes to every renderer connected to this adapter */
  broadcast?: (channel: string, payload: unknown) => void
  /** Adapter-owned one-shot URL for large bytes returned to a renderer. */
  handoffBytes?: (bytes: Uint8Array) => string
  /** Open a local file in this host's editor or offer it as a browser download. */
  openFile?: (filePath: string) => Promise<boolean>
  editor?: {
    open(target: EditorTarget): boolean | Promise<boolean>
    /** Navigate to a fresh Docs tab that can claim this one-shot result. */
    openDocsResult?(ticket: string): void
    /** Additional grants for this sender, such as OS file drops. */
    canOpen?(path: string): boolean
    /** Hosts with a custom native dialog can remember the last directory. */
    pickFiles?(): Promise<readonly string[]>
  }
  /** Open a validated external URL in the host browser. */
  openExternal?: (url: string) => Promise<void> | void
  /** Host presentation controls. The core owns the request; adapters own windows. */
  presentFullScreen?: (on: boolean) => Promise<void> | void
  presentNewTab?: (title: string) => Promise<boolean> | boolean
  screenCapture?: {
    sources(): Promise<unknown>
    capture(input: unknown): Promise<unknown>
  }
  dialog?: ApiDialogContext
  clipboard?: ApiClipboardContext
  writeClipboardImage?: (image: {
    dataBase64: string
    mime: string
    html: string
  }) => boolean | Promise<boolean>
  spellChecker?: {
    /** Dictionary shared by renderers in this host session. */
    scopeId?: string
    /** False on hosts that select text spelling languages automatically. */
    followsTextLanguage?: boolean
    addWord(word: string): boolean | Promise<boolean>
    removeWord(word: string): void | Promise<void>
    replaceMisspelling(word: string): void | Promise<void>
    activeLanguages(): string[]
    availableLanguages(): string[]
    setLanguages(languages: string[]): void
  }
  persistIgnoredSpellWords?: (words: string[]) => void | Promise<void>
  /** cancelled when the invoking renderer or transport connection closes */
  signal?: AbortSignal
}

export interface ApiClipboardContext {
  availableFormats(): string[]
  readText(): string
  readBuffer(format: string): Uint8Array
  readImagePng(): Uint8Array | null
  hasElementMarker(token: string): boolean
  writeBuffer(format: string, bytes: Uint8Array): void
  writePngWithElementMarker(token: string, bytes: Uint8Array): boolean
}

export interface ApiDialogContext {
  showOpenDialog(
    options?: ApiFileDialogOptions,
  ): Promise<{ canceled: boolean; filePaths: string[] }>
  showSaveDialog(options?: ApiFileDialogOptions): Promise<{ canceled: boolean; filePath?: string }>
  showMessageBox(options: ApiMessageBoxOptions): Promise<{ response: number; checkboxChecked?: boolean }>
}

export interface ApiFileDialogOptions {
  title?: string
  defaultPath?: string
  buttonLabel?: string
  filters?: Array<{ name: string; extensions: string[] }>
  properties?: string[]
}

export interface ApiMessageBoxOptions {
  checkboxLabel?: string
  noLink?: boolean
  title?: string
  message: string
  detail?: string
  buttons?: string[]
  defaultId?: number
  cancelId?: number
  type?: 'none' | 'info' | 'error' | 'question' | 'warning'
}

export interface BackendCoreLike {
  has(method: string): boolean
  methods?(): string[]
  invokeSync?(method: string, params?: unknown, ctx?: ApiContext): unknown
  invoke(method: string, params?: unknown, ctx?: ApiContext): Promise<unknown>
}

/** Typed caller implemented on top of any adapter. */
export interface ApiClient {
  call<M extends ApiMethod>(method: M, params?: ApiParams<M>): Promise<ApiResult<M>>
}

export interface RpcRequest {
  method: string
  params?: unknown
}

export type RpcResponse =
  { ok: true; result: unknown } | { ok: false; error: import('./errors').ApiErrorPayload }
