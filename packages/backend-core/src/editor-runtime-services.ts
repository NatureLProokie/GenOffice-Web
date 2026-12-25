import type { BackendCore } from './core'
import type { ApiContext } from '@genoffice/api-contract'
import type { registerEditorRuntimeService, EditorRuntimeController, DocsOpenedDocument } from './editor-runtime-service'
import type { DocsAttachmentMessages } from './docs-attachments-service'
import type { DocsPdfHostOptions } from './docs-pdf-service'
import type { DocsCloseLabels } from './docs-close-service'
import { registerDocsServices } from './docs-services'
import { registerSheetsServices,type SheetsServicesOptions } from './sheets-services'
export { registerDocsServices, registerSheetsServices }
import { registerSlidesServices, type SlidesHostOptions } from './slides-services'

export interface EditorRuntimeServicesOptions extends SlidesHostOptions, SheetsServicesOptions {
  openLinkSource?: Parameters<typeof registerEditorRuntimeService>[1]['openLinkSource']
  htmlDocx?: Parameters<typeof registerEditorRuntimeService>[1]['htmlDocx']
  uniquePath: (dir: string, fileName: string) => string
  canOpenDocsPath?: (senderId: number, filePath: string) => boolean
  consumeDocsPendingOpen?: (senderId: number) => string | {bytes: Uint8Array} | null
  openDocsResultTab?: (bytes: Uint8Array) => void
  canDocsWritePath?: (senderId: number, filePath: string) => boolean
  canReadDocsAttachmentPath?: (context: ApiContext, filePath: string) => boolean
  docsAttachmentMessages?: () => DocsAttachmentMessages
  isDocsRendererTornDown?: (senderId: number) => boolean
  consumeDocsNewBlank?: (senderId: number) => boolean
  consumeDocsAiContent?: (senderId: number) => unknown
  consumeDocsHeadlessExport?: (senderId: number) => unknown
  detachedWindowCount?: () => number
  systemLocale?: () => string
  externalChangePrompt?: () => {
    message: string
    detail: string
    overwrite: string
    cancel: string
  }
  recoveryPrompt?: NonNullable<Parameters<typeof registerEditorRuntimeService>[1]['recoveryPrompt']>
  onDocsKeyOverridesChanged?: Parameters<
    typeof registerEditorRuntimeService
  >[1]['onDocsKeyOverridesChanged']
  onDocsFileMoved?: Parameters<typeof registerEditorRuntimeService>[1]['onDocsFileMoved']
  docsDialogLabels?: Parameters<typeof registerEditorRuntimeService>[1]['docsDialogLabels']
  docsCloseLabels?: () => DocsCloseLabels
  canDocsSaveToPath?: Parameters<typeof registerEditorRuntimeService>[1]['canDocsSaveToPath']
  docsFiles?: Parameters<typeof registerEditorRuntimeService>[1]['docsFiles']
  docsPdf?: DocsPdfHostOptions
  onDocsOpened?: (context: ApiContext, document: DocsOpenedDocument) => void | Promise<void>
  shouldArchiveOriginal?: (path: string) => boolean
  docsSaveAsDialogOptions?: () => {
    title: string
    filters: Array<{ name: string; extensions: string[] }>
  }
  docsSaveAsExportFormat?: (filePath: string) => string | null
  docsSaveImageDialog?: Parameters<typeof registerEditorRuntimeService>[1]['docsSaveImageDialog']
  onDocsExportSelected?: (
    context: ApiContext,
    filePath: string,
    format: string,
  ) => boolean | Promise<boolean>
  onDocsSaved?: (
    context: ApiContext,
    document: DocsOpenedDocument,
  ) => string | void | Promise<string | void>

}

export function registerEditorRuntimeServices(
  core: BackendCore,
  options: EditorRuntimeServicesOptions,
): {
  close(): Promise<void>
  slides: ReturnType<typeof registerSlidesServices>
  docs: EditorRuntimeController
  docsClose: ReturnType<typeof registerDocsServices>['docsClose']
  sheets: ReturnType<typeof registerSheetsServices>
} {
  const {docs,docsClose,close:closeDocs}=registerDocsServices(core,options)
  const sheetsRuntime=registerSheetsServices(core,options)
  const slides = registerSlidesServices(core, options)
  return { ...sheetsRuntime, docs, docsClose, slides, sheets: sheetsRuntime,
    async close() { await Promise.all([sheetsRuntime.close(), slides.close(), closeDocs()]) },
  }
}
