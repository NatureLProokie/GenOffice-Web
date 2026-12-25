import type {ApiContext} from '@genoffice/api-contract'
import { atomicWriteFile } from './atomic-write'
import { buildPrintableHtml, type PrintableHtml } from '@genoffice/electron-utils/print-html-pdf'

export interface GeneratedDocumentRequest {
  type?: unknown
  title?: unknown
  content?: unknown
}

export interface GeneratedDocumentResult {
  ok: boolean
  path?: string
  error?: string
}

export interface GeneratedDocumentHost {
  defaultDirectory(): string
  uniquePath(directory: string, fileName: string): string
  /** Desktop Docs creates a blank renderer tab and lets its editor save the DOCX. */
  createDocxInEditor?(title: string, html: string): Promise<GeneratedDocumentResult>
  /** Pure Node hosts render DOCX bytes without opening a renderer tab. */
  renderDocx?(title: string, html: string): Promise<Uint8Array>
  renderPdf?(title: string, html: PrintableHtml): Promise<Uint8Array>
  onCreated?(path: string): void | Promise<void>
  openCreated?(path: string): void | Promise<void>
}

export function sanitizeGeneratedDocumentName(value: unknown): string {
  const cleaned = String(value ?? '')
    // Reject separators, Windows-invalid filename characters and control bytes.
    // eslint-disable-next-line no-control-regex
    .replace(/[/\\:*?"<>|\u0000-\u001f]/g, '_')
    .trim()
    .slice(0, 80)
    .trim()
  return cleaned && cleaned !== '.' && cleaned !== '..' ? cleaned : 'Untitled'
}

/** Shared validation, naming, and file creation for the AI create_document tool. */
export async function createGeneratedDocument(
  request: unknown,
  host: GeneratedDocumentHost,
): Promise<GeneratedDocumentResult> {
  const value =
    request !== null && typeof request === 'object' ? (request as GeneratedDocumentRequest) : {}
  const type = value.type
  const title = sanitizeGeneratedDocumentName(value.title)
  const content = String(value.content ?? '')
  if (!content.trim()) return { ok: false, error: 'content must not be empty' }
  if (type !== 'docx' && type !== 'pdf' && type !== 'md' && type !== 'html')
    return { ok: false, error: 'unsupported document type' }

  try {
    if (type === 'docx' && host.createDocxInEditor)
      return await host.createDocxInEditor(title, content)
    if (type === 'docx' && !host.renderDocx)
      return { ok: false, error: 'DOCX rendering is unavailable in this host.' }
    if (type === 'pdf' && !host.renderPdf)
      return { ok: false, error: 'PDF rendering is unavailable in this host.' }

    const filePath = host.uniquePath(host.defaultDirectory(), title + '.' + type)
    const bytes =
      type === 'docx'
        ? await host.renderDocx!(title, content)
        : type === 'pdf'
          ? await host.renderPdf!(title, buildPrintableHtml(title, content))
          : Buffer.from(content, 'utf8')
    await atomicWriteFile(filePath, bytes)
    await host.onCreated?.(filePath)
    await host.openCreated?.(filePath)
    return { ok: true, path: filePath }
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) }
  }
}

/** Validate the result returned by the host's generated-document callback. */
export async function runDocumentCreator(
 create: ((request:unknown,context:ApiContext)=>Promise<unknown>)|undefined,request:unknown,context:ApiContext,
):Promise<GeneratedDocumentResult>{
 if(!create)return {ok:false,error:'Document creation is unavailable in this host.'}
 try{
   const result=await create(request,context)
   if(result && typeof result==='object' && 'ok' in result && typeof result.ok==='boolean'){
     return {ok:result.ok,...('path' in result && typeof result.path==='string'?{path:result.path}:{}),...('error' in result && typeof result.error==='string'?{error:result.error}:{})}
   }
   return {ok:false,error:'Document creation returned an invalid result.'}
 }catch(error){return {ok:false,error:error instanceof Error?error.message:String(error)}}
}
