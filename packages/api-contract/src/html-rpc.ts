import type { HtmlApi } from './html'

type HtmlMethod<Key extends keyof HtmlApi> = {
  params: Parameters<HtmlApi[Key]> extends []
    ? void
    : Parameters<HtmlApi[Key]> extends [infer Param]
      ? Param
      : Parameters<HtmlApi[Key]>
  result: Awaited<ReturnType<HtmlApi[Key]>>
}

export interface HtmlRpcContract {
  'html:consume-pending': HtmlMethod<'consumePending'>
  'html:consume-headless-export': HtmlMethod<'consumeHeadlessExport'>
  'html:read-file': HtmlMethod<'readFile'>
  'html:preview-update': HtmlMethod<'updatePreview'>
  'html:preview-info': HtmlMethod<'getPreviewInfo'>
  'html:present-fullscreen': HtmlMethod<'setPresentFullScreen'>
  'html:present-new-tab': HtmlMethod<'presentInNewTab'>
  'html:fetch-image': HtmlMethod<'fetchImage'>
  'html:ai-generate-image': HtmlMethod<'aiGenerateImage'>
  'html:save': HtmlMethod<'save'>
  'html:ack-file-changed-on-disk': HtmlMethod<'ackFileChangedOnDisk'>
  'html:pick-image': HtmlMethod<'pickImage'>
  'html:save-image': HtmlMethod<'saveImage'>
  'html:read-image': HtmlMethod<'readImage'>
  'html:files-pick': HtmlMethod<'pickAttachments'>
  'html:files-add': HtmlMethod<'addAttachmentPaths'>
  'html:files-add-pasted-image': HtmlMethod<'addPastedImage'>
  'html:files-read': HtmlMethod<'readAttachment'>
  'html:files-read-image': HtmlMethod<'readAttachmentImage'>
  'html:export-docx': HtmlMethod<'exportDocx'>
  'html:export-pdf': HtmlMethod<'exportPdf'>
  'html:export-html': HtmlMethod<'exportHtml'>
  'html:print-html': HtmlMethod<'printHtml'>
  'html:read-asset': {
    params: { path: string; accept?: string }
    result: { status: number; bytes?: Uint8Array; mime?: string }
  }
  'html:read-preview': {
    params: number
    result: { text: string; baseHref: string | null; bytes: Uint8Array } | null
  }
  'html:discard-pending-assets': {
    params: void
    result: { deleted: string[]; preserved: string[]; errors: string[] }
  }
}
