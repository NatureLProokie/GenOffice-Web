import type { BackendCore } from './core'
import type { EditorRuntimeServicesOptions } from './editor-runtime-services'
import { registerDocsAttachmentsService } from './docs-attachments-service'
import { registerEditorRuntimeService } from './editor-runtime-service'
import { registerDocsPdfService } from './docs-pdf-service'
import { registerDocsSpellService } from './docs-spell-service'
import { registerDocsCloseService } from './docs-close-service'
/** Register the editor runtime implementations shared by the Node entrypoints. */
export function registerDocsServices(core:BackendCore,options:Omit<EditorRuntimeServicesOptions,'sidecarPath'|'language'>){
  const docs = registerEditorRuntimeService(core, {
    library: options.library,
    userDataDir: options.userDataDir,
    defaultSaveDir: options.defaultSaveDir,
    authorName: options.authorName,
    createDocument: options.createDocument,
    openLinkSource: options.openLinkSource,
    htmlDocx: options.htmlDocx,
    uniquePath: options.uniquePath,
    canOpenDocsPath: options.canOpenDocsPath,
    consumeDocsPendingOpen: options.consumeDocsPendingOpen,
    openDocsResultTab: options.openDocsResultTab,
    canDocsWritePath: options.canDocsWritePath,
    isDocsRendererTornDown: options.isDocsRendererTornDown,
    consumeDocsNewBlank: options.consumeDocsNewBlank,
    consumeDocsAiContent: options.consumeDocsAiContent,
    consumeDocsHeadlessExport: options.consumeDocsHeadlessExport,
    detachedWindowCount: options.detachedWindowCount,
    systemLocale: options.systemLocale,
    externalChangePrompt: options.externalChangePrompt,
    recoveryPrompt: options.recoveryPrompt,
    onDocsKeyOverridesChanged: options.onDocsKeyOverridesChanged,
    onDocsFileMoved: options.onDocsFileMoved,
    docsDialogLabels: options.docsDialogLabels,
    canDocsSaveToPath: options.canDocsSaveToPath,
    docsFiles: options.docsFiles,
    onDocsOpened: options.onDocsOpened,
    shouldArchiveOriginal: options.shouldArchiveOriginal,
    docsSaveAsDialogOptions: options.docsSaveAsDialogOptions,
    docsSaveAsExportFormat: options.docsSaveAsExportFormat,
    docsSaveImageDialog: options.docsSaveImageDialog,
    onDocsExportSelected: options.onDocsExportSelected,
    onDocsSaved: options.onDocsSaved,
  })
  const docsClose = registerDocsCloseService(core, {
    discard: (context, path) => docs.discardRecovery(context, path),
    labels: options.docsCloseLabels,
  })
  registerDocsSpellService(core)
  registerDocsAttachmentsService(core, {
    canReadPath: options.canReadDocsAttachmentPath,
    onPathsGranted: options.onAttachmentPathsGranted,
    messages: options.docsAttachmentMessages,
  })
  const docsPdf = registerDocsPdfService(core, options.docsPdf)
  return {docs,docsClose,close:()=>docsPdf.close()}
}
