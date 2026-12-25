import type { BackendCore } from './core'
import type { ApiContext } from '@genoffice/api-contract'
import type { LibraryStore } from './library'
import type { DocsAttachmentMessages } from './docs-attachments-service'
import { registerDocsAttachmentsService } from './docs-attachments-service'
import { registerSheetsRuntimeService } from './sheets-runtime-service'
export interface SheetsServicesOptions {
  library: LibraryStore
  userDataDir: string
  defaultSaveDir: () => string
  activateSheetsTab?: (context:ApiContext)=>void
  revealSheetsSource?: (context:ApiContext,path:string)=>void
  onSheetsGeneratedFile?: (context: ApiContext, path: string) => void | Promise<void>
  sheetsCsvSaveConfirmLabels?: Parameters<
    typeof registerSheetsRuntimeService
  >[1]['csvSaveConfirmLabels']
  authorName: () => string
  createDocument?: Parameters<typeof registerSheetsRuntimeService>[1]['createDocument']
  sidecarPath: string
  language: () => string
  numberLocale?: () => string
  isTrustedSheetsRenderer?: (senderId: number) => boolean
  canReadSheetsImage?: (senderId: number, path: string) => boolean
  canReadSheetsAttachmentPath?: (context: ApiContext, filePath: string) => boolean
  onAttachmentPathsGranted?: (context: ApiContext, filePaths: string[]) => void
  sheetsAttachmentMessages?: () => DocsAttachmentMessages
  onSheetsFileOpened?: (context: ApiContext, path: string) => string | void | Promise<string | void>
  sheetsRenderPdf?: Parameters<typeof registerSheetsRuntimeService>[1]['renderPdf']
  sheetsChoosePdfExportPath?: Parameters<
    typeof registerSheetsRuntimeService
  >[1]['choosePdfExportPath']
  canExportSheetsPdfPath?: Parameters<typeof registerSheetsRuntimeService>[1]['canExportPdfPath']
  consumeSheetsNewBlank?: () => boolean
  hasQueuedWorkbook?: (senderId: number) => boolean
  consumeQueuedWorkbook?: (senderId: number) => string | null
  consumeSheetsHeadlessExport?: (senderId: number) => string | null
  isSheetsHeadlessExport?: (senderId: number) => boolean
  canReadSheetsMergeSource?: (senderId: number, path: string) => boolean
  canWriteSheetsSaveTarget?: (senderId: number, path: string) => boolean
  sheetsRecoveryPrompt?: (
    senderId: number,
    filePath: string,
    recoveryPath: string,
    onDisk: boolean,
  ) => Promise<'restore' | 'discard' | 'dismissed'>
}
export function registerSheetsServices(core:BackendCore,options:SheetsServicesOptions){
  core.register('user:display-name', (_params, ctx) => {
    if (
      ctx.transport === 'electron' &&
      (typeof ctx.senderId !== 'number' || options.isTrustedSheetsRenderer?.(ctx.senderId) !== true)
    ) {
      throw new Error('Untrusted IPC sender.')
    }
    return options.authorName()
  })
  registerDocsAttachmentsService(core, {
    channelPrefix: 'sheets:',
    ...(options.canReadSheetsAttachmentPath && {canReadPath:options.canReadSheetsAttachmentPath}),
    ...(options.onAttachmentPathsGranted && {onPathsGranted:options.onAttachmentPathsGranted}),
    ...(options.sheetsAttachmentMessages && {messages:options.sheetsAttachmentMessages}),
  })
  const sheetsRuntime = registerSheetsRuntimeService(core, {
    sidecarPath: options.sidecarPath,
    userDataDir: options.userDataDir,
    defaultSaveDir: options.defaultSaveDir,
    ...(options.activateSheetsTab && {activateTab:options.activateSheetsTab}),
    ...(options.revealSheetsSource && {revealSource:options.revealSheetsSource}),
    ...(options.createDocument && {createDocument:options.createDocument}),
    ...(options.onSheetsGeneratedFile && {onGeneratedFile:options.onSheetsGeneratedFile}),
    ...(options.sheetsCsvSaveConfirmLabels && {csvSaveConfirmLabels:options.sheetsCsvSaveConfirmLabels}),
    language: options.language,
    library: options.library,
    ...(options.numberLocale && {numberLocale:options.numberLocale}),
    ...(options.consumeSheetsNewBlank && {consumeNewBlank:options.consumeSheetsNewBlank}),
    ...(options.hasQueuedWorkbook && {hasQueuedWorkbook:options.hasQueuedWorkbook}),
    ...(options.consumeQueuedWorkbook && {consumeQueuedWorkbook:options.consumeQueuedWorkbook}),
    ...(options.consumeSheetsHeadlessExport && {consumeHeadlessExport:options.consumeSheetsHeadlessExport}),
    ...(options.isSheetsHeadlessExport && {isHeadlessExport:options.isSheetsHeadlessExport}),
    canReadLocalImage: (context, path) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? options.canReadSheetsImage?.(context.senderId, path) === true
        : false,
    canReadMergeSource: (context, path) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? options.canReadSheetsMergeSource?.(context.senderId, path) === true
        : true,
    canWriteSaveTarget: (context, path) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? options.canWriteSheetsSaveTarget?.(context.senderId, path) === true
        : false,
    ...(options.sheetsRecoveryPrompt === undefined
      ? {}
      : {
          chooseRecovery: (
            context: ApiContext,
            filePath: string,
            recoveryPath: string,
            onDisk: boolean,
          ) =>
            context.transport === 'electron' && typeof context.senderId === 'number'
              ? options.sheetsRecoveryPrompt!(context.senderId, filePath, recoveryPath, onDisk)
              : Promise.resolve('dismissed' as const),
        }),
    ...(options.onSheetsFileOpened && {onFileOpened:options.onSheetsFileOpened}),
    ...(options.sheetsRenderPdf && {renderPdf:options.sheetsRenderPdf}),
    ...(options.sheetsChoosePdfExportPath && {choosePdfExportPath:options.sheetsChoosePdfExportPath}),
    ...(options.canExportSheetsPdfPath && {canExportPdfPath:options.canExportSheetsPdfPath}),
  })
  return sheetsRuntime
}
