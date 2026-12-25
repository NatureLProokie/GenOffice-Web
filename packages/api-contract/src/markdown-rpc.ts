import type { MarkdownApi } from './markdown'

type MarkdownMethod<Key extends keyof MarkdownApi> = {
  params: Parameters<MarkdownApi[Key]> extends []
    ? void
    : Parameters<MarkdownApi[Key]> extends [infer Param]
      ? Param
      : Parameters<MarkdownApi[Key]>
  result: Awaited<ReturnType<MarkdownApi[Key]>>
}

export interface MarkdownRpcContract {
  'markdown:consume-pending': MarkdownMethod<'consumePending'>
  'markdown:consume-headless-export': MarkdownMethod<'consumeHeadlessExport'>
  'markdown:read-file': MarkdownMethod<'readFile'>
  'markdown:resolve-wiki-links': MarkdownMethod<'resolveWikiLinks'>
  'markdown:remember-wiki-fragment': MarkdownMethod<'rememberWikiFragment'>
  'markdown:take-wiki-fragment': MarkdownMethod<'takeWikiFragment'>
  'markdown:list-wiki-notes': MarkdownMethod<'listWikiNotes'>
  'markdown:create-wiki-note': MarkdownMethod<'createWikiNote'>
  'markdown:wiki-heads': MarkdownMethod<'wikiHeads'>
  'markdown:wiki-backlinks': MarkdownMethod<'wikiBacklinks'>
  'markdown:wiki-tags': MarkdownMethod<'wikiTags'>
  'markdown:wiki-graph': MarkdownMethod<'wikiGraph'>
  'markdown:save': MarkdownMethod<'save'>
  'markdown:ack-file-changed-on-disk': MarkdownMethod<'ackFileChangedOnDisk'>
  'markdown:pick-image': MarkdownMethod<'pickImage'>
  'markdown:save-image': MarkdownMethod<'saveImage'>
  'markdown:read-image': MarkdownMethod<'readImage'>
  'markdown:save-image-as': MarkdownMethod<'saveImageAs'>
  'markdown:get-image-host': MarkdownMethod<'getImageHost'>
  'markdown:set-image-host': MarkdownMethod<'setImageHost'>
  'markdown:get-theme': MarkdownMethod<'getMarkdownTheme'>
  'markdown:set-theme': MarkdownMethod<'setMarkdownTheme'>
  'markdown:get-page-size': MarkdownMethod<'getMarkdownPageSize'>
  'markdown:set-page-size': MarkdownMethod<'setMarkdownPageSize'>
  'markdown:upload-image': MarkdownMethod<'uploadImage'>
  'markdown:ai-generate-image': MarkdownMethod<'aiGenerateImage'>
  'markdown:export-docx': MarkdownMethod<'exportDocx'>
  'markdown:export-pdf': MarkdownMethod<'exportPdf'>
  'markdown:prepare-image-export': MarkdownMethod<'prepareImageExport'>
  'markdown:write-export-image': MarkdownMethod<'writeExportImage'>
  'markdown:finish-image-export': MarkdownMethod<'finishImageExport'>
  'markdown:read-asset': {
    params: string
    result: { bytes: Uint8Array; mime: string } | null
  }
  'markdown:read-remote-image': MarkdownMethod<'readImage'>
  'markdown:discard-pending-assets': {
    params: void
    result: { deleted: string[]; preserved: string[]; errors: string[] }
  }
}
