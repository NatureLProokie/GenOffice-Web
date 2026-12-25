import type { BackendCore } from './core'
import type { LibraryStore } from './library'
import type { ApiContext } from '@genoffice/api-contract'
import {
  registerSlidesRuntimeService,
  type SlidesChartSchemeLabels,
  type SlidesSession,
} from './slides-runtime-service'
import { registerSlidesAttachmentsService } from './slides-attachments-service'
import { registerSlidesAiService, type SlidesAiMessages } from './slides-ai-service'
import type { FontStoreEnv } from '@genoffice/electron-utils/font-store'

/** Host callbacks shared by the shell and the standalone Slides app. */
export interface SlidesHostOptions {
  slidesMediaLoginError?: () => string
  slidesAiMessages?: () => SlidesAiMessages
  getSlidesSession?: (context: ApiContext) => SlidesSession | null | undefined
  canEditSlides?: (context: ApiContext) => boolean
  slidesImageToPng?: Parameters<typeof registerSlidesRuntimeService>[1]['imageToPng']
  slidesImageThumbnail?: Parameters<typeof registerSlidesRuntimeService>[1]['imageThumbnail']
  slidesImageCodec?: Parameters<typeof registerSlidesRuntimeService>[1]['imageCodec']
  slidesObjectPreview?: Parameters<typeof registerSlidesRuntimeService>[1]['objectPreview']
  slidesObjectLabels?: Parameters<typeof registerSlidesRuntimeService>[1]['objectLabels']
  slidesOpenSessions?: Parameters<typeof registerSlidesRuntimeService>[1]['openSessions']
  slidesPresenterId?: Parameters<typeof registerSlidesRuntimeService>[1]['presenterId']
  prepareLinkedSlidesSession?: Parameters<
    typeof registerSlidesRuntimeService
  >[1]['prepareLinkedSession']
  slidesLinkedLabels?: Parameters<typeof registerSlidesRuntimeService>[1]['linkedLabels']
  onSlidesSessionOpened?: (context: ApiContext, session: SlidesSession) => void
  onSlidesSessionChanged?: (context: ApiContext, session: SlidesSession) => void
  onSlidesHistoryChanged?: (context: ApiContext, session: SlidesSession) => void
  onSlidesFileMoved?: Parameters<typeof registerSlidesRuntimeService>[1]['onFileMoved']
  slidesUntitledSavePath?: Parameters<typeof registerSlidesRuntimeService>[1]['untitledSavePath']
  slidesSaveAsPath?: Parameters<typeof registerSlidesRuntimeService>[1]['saveAsPath']
  onSlidesSaved?: Parameters<typeof registerSlidesRuntimeService>[1]['onSaved']
  onSlidesFileOpened?: (context: ApiContext, path: string) => string | void | Promise<string | void>
  slidesClipboardProbe?: () => boolean
  slidesFontStore?: () => FontStoreEnv
  slidesFontMetrics?: Parameters<typeof registerSlidesRuntimeService>[1]['fontMetrics']
  slidesPdfWindow?: Parameters<typeof registerSlidesRuntimeService>[1]['createPdfWindow']
  canExportSlidesPdfPath?: Parameters<typeof registerSlidesRuntimeService>[1]['canExportPdfPath']
  onSlidesPdfExported?: Parameters<typeof registerSlidesRuntimeService>[1]['onPdfExported']
  onSlidesFontsChanged?: (context: ApiContext) => void
  canReadSlidesMediaPath?: (senderId: number, path: string) => boolean
  canReadSlidesAttachmentPath?: (senderId: number, path: string) => boolean
  slidesChartSchemeLabels?: () => SlidesChartSchemeLabels
  consumeSlidesHeadlessExport?: (senderId: number) => string | null
  consumeSlidesPendingPath?: (senderId: number) => string | null
  canOpenSlidesPath?: (senderId: number, path: string) => boolean
  prepareSlidesPath?: (context: ApiContext, path: string) => Promise<string | null>
  readSlidesOpenFile?: (
    context: ApiContext,
    path: string,
  ) => Promise<{ bytes: Uint8Array; recovered?: boolean }>
  pickSlidesOpenPath?: (context: ApiContext) => Promise<string | null>
}

interface SlidesServicesOptions extends SlidesHostOptions {
  library: LibraryStore
  userDataDir: string
  defaultSaveDir: () => string
  authorName: () => string
  uniquePath: (dir: string, fileName: string) => string
  createDocument?: Parameters<typeof registerSlidesRuntimeService>[1]['createDocument']
}

export function registerSlidesServices(core: BackendCore, options: SlidesServicesOptions) {
  registerSlidesAiService(core, {
    userDataDir: options.userDataDir,
    messages: options.slidesAiMessages,
  })
  const runtime = registerSlidesRuntimeService(core, {
    userDataDir: options.userDataDir,
    defaultSaveDir: options.defaultSaveDir,
    library: options.library,
    mediaLoginError: options.slidesMediaLoginError,
    createDocument: options.createDocument,
    uniquePath: options.uniquePath,
    authorName: options.authorName,
    consumeHeadlessExport: options.consumeSlidesHeadlessExport,
    consumePendingPath: options.consumeSlidesPendingPath,
    canOpenPath: (context, path) =>
      context.transport !== 'electron' ||
      (typeof context.senderId === 'number' &&
        options.canOpenSlidesPath?.(context.senderId, path) === true),
    prepareOpenPath: options.prepareSlidesPath,
    readOpenFile: options.readSlidesOpenFile,
    pickOpenPath: options.pickSlidesOpenPath,
    onFileOpened: options.onSlidesFileOpened,
    untitledSavePath: options.slidesUntitledSavePath,
    saveAsPath: options.slidesSaveAsPath,
    onSaved: options.onSlidesSaved,
    clipboardProbe: options.slidesClipboardProbe,
    canReadMediaPath: (context, path) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? options.canReadSlidesMediaPath?.(context.senderId, path) === true
        : false,
    chartSchemeLabels: options.slidesChartSchemeLabels,
    fontMetrics: options.slidesFontMetrics,
    fontStore: options.slidesFontStore,
    createPdfWindow: options.slidesPdfWindow,
    canExportPdfPath: options.canExportSlidesPdfPath,
    onPdfExported: options.onSlidesPdfExported,
    onFontsChanged: options.onSlidesFontsChanged,
    getSession: options.getSlidesSession,
    canEdit: options.canEditSlides,
    imageToPng: options.slidesImageToPng,
    imageThumbnail: options.slidesImageThumbnail,
    imageCodec: options.slidesImageCodec,
    objectPreview: options.slidesObjectPreview,
    objectLabels: options.slidesObjectLabels,
    openSessions: options.slidesOpenSessions,
    presenterId: options.slidesPresenterId,
    prepareLinkedSession: options.prepareLinkedSlidesSession,
    linkedLabels: options.slidesLinkedLabels,
    onSessionOpened: options.onSlidesSessionOpened,
    onSessionChanged: options.onSlidesSessionChanged,
    onHistoryChanged: options.onSlidesHistoryChanged,
    onFileMoved: options.onSlidesFileMoved,
  })
  registerSlidesAttachmentsService(core, {
    userDataDir: options.userDataDir,
    activePath: runtime.activePath,
    canReadPath: (context, path) =>
      context.transport === 'electron' && typeof context.senderId === 'number'
        ? options.canReadSlidesAttachmentPath?.(context.senderId, path) === true
        : false,
  })
  return runtime
}
