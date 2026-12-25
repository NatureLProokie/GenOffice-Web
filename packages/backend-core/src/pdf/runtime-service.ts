import {registerPdfCertificates,type Certificates} from './certificate-service'
import type * as Pdf from '@genoffice/api-contract/pdf-editing'
import {
  copyFile,
  mkdir,
  mkdtemp,
  open,
  readFile,
  rm,
  stat,
  constants as fsConstants,
  writeFile,
} from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'
import { randomUUID } from 'node:crypto'
import { ApiError } from '@genoffice/api-contract'
import type { ApiContext } from '@genoffice/api-contract'
import { standardPapers } from '@genoffice/electron-utils/paper-sizes'
import type { PaperSize } from '@genoffice/electron-utils/paper-sizes'
import type { BackendCore } from '../core'
import {PDFDocument} from 'pdf-lib'
import {writePdfAtomically} from './atomic-write'
import { atomicWriteFile, atomicCopyFile } from '../atomic-write'
import { rendererStateKey } from '../renderer-state-key'
import { createBlankPdfFile } from './blank-pdf'
import { autoRenamePdfFile } from './auto-rename'
import { CertificateEncryptionError, decryptDocument, WrongPasswordError } from './pdf-crypt'
import { hasXfaMarker } from './shared/xfa-marker'
import { scanFile } from './file-scan'
import {
  carriesOldVersions,
  editPdfFile,
  extractPagesBytes,
  insertBlankPageBytes,
  insertPdfIn,
  loadPdfFile,
  mergePagesBytes,
  mergePdfBytes,
  readStaticFormFillsAt,
  replacePagesIn,
  savePdfToPath,
  setPageSizeIn,
  splitPagesBytes,
  splitPdfBytes,
  cropPagesIn,
} from './save-pdf'
import { shrinkDocument } from './pdf-shrink'
import {type CreateDocumentRequest,type SavePdfRequest} from './shared/ipc'
import { readPdfFileChunk } from './file-read'
import { readPdfText } from './read-text'
import { readPdfSignaturesAt } from './pdf-signatures'
import { imposePrintFile } from './print-imposition'
import { sanitizePrintLayout } from './shared/print-layout'
import { buildExportImagePaths, hasValidExportPageNumbers } from './export-images'
import {
  loadSignatures,
  saveSignatures,
  addSignature,
  removeSignature,
  isSignatureData,
} from './signature-store'
import { uniqueGeneratedPdfPath } from './generated-output'
import { isSamePdfFile } from './file-identity'
import { readMergeInputs } from './merge-inputs'
import { validateRedactionRegions } from './redaction'
import {
  convertPdfOfficeBytes,
  isPdfOfficeFormat, officeNotice,
  defaultPdfOfficeName,
  type PdfOfficeFormat,
  type PdfOfficeConversionOptions,
  type PdfOfficeConversionResult,
} from './office-conversion'
import type { PdfOfficeConvertRequest,PdfOfficeRunResult } from '@genoffice/api-contract'

const MAX_CREATE_DOCUMENT_TITLE_CHARS = 200
const MAX_CREATE_DOCUMENT_CONTENT_CHARS = 2_000_000

function parseCreateDocumentRequest(request: unknown): CreateDocumentRequest | null {
  if (!request || typeof request !== 'object') return null
  const { type, title, content } = request as Record<string, unknown>
  if (type !== 'docx' && type !== 'pdf' && type !== 'md' && type !== 'html') return null
  if (
    typeof title !== 'string' ||
    title.trim() === '' ||
    title.length > MAX_CREATE_DOCUMENT_TITLE_CHARS
  )
    return null
  if (
    typeof content !== 'string' ||
    content.trim() === '' ||
    content.length > MAX_CREATE_DOCUMENT_CONTENT_CHARS
  )
    return null
  return { type, title: title.trim(), content }
}

interface PdfSession {
  context?:ApiContext
  certificates:Certificates
  signing?:boolean
  path: string | null
  grants: Set<string>
  untitled: Set<string>
  dirty: boolean
  redactionPath?: string
  saveAsTarget?: string
  saveAsInFlight?: boolean
  saveQueue?: Promise<unknown>
  officeTarget?: string
  officeFormat?: PdfOfficeFormat
  officeInFlight?: boolean
  officeGeneration?: number
  snapshotDir?:Promise<string>
  snapshots:Map<string,string>
  printDirectory?: Promise<string>
  printFiles: Set<string>
}

export interface PdfRuntimeService {
  track(context: ApiContext, path?: string | null, untitled?: boolean): void
  forget(context: ApiContext): void
  canRead(context:ApiContext,path:string):boolean
  imposePrintBytes(context: ApiContext, request: unknown): Promise<Uint8Array>
  releaseCertificate(context:ApiContext,id:string):void
  isDirty(context: ApiContext): boolean
  setDirty(context: ApiContext, dirty: boolean): Promise<void>
  fileRenamed(context: ApiContext, oldPath: string, newPath: string): void
  requestSaveAs(context: ApiContext, targetPath: string): Promise<boolean>
  resolveSaveAs(context: ApiContext, ok: boolean): void
  convertOfficeBytes(
    context: ApiContext,
    request: PdfOfficeConvertRequest,
    onProgress?: (page: number, total: number) => void,
  ): Promise<PdfOfficeConversionResult>
}

export interface PdfOfficeHost {
  flush():Promise<boolean>
  pick(defaultPath:string):Promise<{canceled:boolean;filePath?:string}>
  prepareTarget(target:string):Promise<boolean>
  progress(page:number,total:number):void
  password(retry:boolean):Promise<string|null>
  completed(path:string,notice:ReturnType<typeof officeNotice>):Promise<void>
  failure(message:string,code?:Extract<PdfOfficeConversionResult,{ok:false}>['errorCode']):void
  finish():void
}

export interface PdfRuntimeOptions {
  officeHost?(context:ApiContext,format:PdfOfficeFormat,source:string): PdfOfficeHost|null
  onOfficeBusy?(context:ApiContext):void
  certificateStore?:Pick<typeof import('./system-certificates'),'listSystemCertificates'|'openSystemSigner'>
  userDataDir: string
  defaultSaveDir(): string
  authorName(): string
  defaultZoom(): string
  locale?(): string
  platform?: string
  defaultPrinterName?(): Promise<string | undefined>
  queryPaperSizes?(queue: string): Promise<{ sizes: PaperSize[]; defaultName?: string }>
  createDocument?(request: unknown): Promise<unknown>
  ocrPage?(pngBase64: string): unknown | Promise<unknown>
  onDocumentReplaced?(context: ApiContext, path: string): void
  label?(key:'dlgExportImages'|'dlgInsert'|'dlgSplit'|'dlgReplace'|'dlgRedactCopy'|'dlgPickCertificate'|'dlgSignedCopy'|'filterCertificate'|'filterPdf'):string
  revealFile?(context:ApiContext,path:string):void
  onGeneratedPdf?(context: ApiContext, path: string): boolean | Promise<boolean>
  onAutoRenamed?(context: ApiContext, oldPath: string, newPath: string): void
  officeConversion?: PdfOfficeConversionOptions
  mergeDialogLabels?(): { title: string; filter: string }
  pickMergeFiles?(context: ApiContext): Promise<string[] | null>
  officeConverter?: typeof convertPdfOfficeBytes
  onOfficeConversionProgress?(context: ApiContext, page: number, total: number): void
}

function urlState(context: ApiContext): { path: string | null; isNew: boolean } {
  const raw = context.meta?.url
  if (typeof raw !== 'string') return { path: null, isNew: false }
  try {
    const url = new URL(raw, 'http://localhost')
    return { path: url.searchParams.get('path'), isNew: url.searchParams.get('new') === '1' }
  } catch {
    return { path: null, isNew: false }
  }
}

function errorText(error: unknown): string {
  return error instanceof Error ? error.message : String(error)
}

function cleanName(value: string): string {
  return (
    value
      .replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_')
      .trim()
      .slice(0, 100) || 'Untitled'
  )
}

/** PDF file and document operations shared by the Electron and standalone Node hosts. */
export function registerPdfRuntimeService(
  core: BackendCore,
  options: PdfRuntimeOptions,
): PdfRuntimeService {
  const sessions = new Map<string, PdfSession>()
  const opening = new Map<string, Promise<PdfSession>>()
  const saveAsWaiters = new Map<string, (ok: boolean) => void>()
  const observedSignals = new WeakSet<AbortSignal>()

  core.register('pdf:paper-sizes', async (raw) => {
    const standard = standardPapers(options.locale?.() ?? 'en')
    if (options.platform !== 'darwin' || typeof raw !== 'string' || raw === '*') return standard
    const queue = raw || (await options.defaultPrinterName?.()) || ''
    if (!queue || !options.queryPaperSizes) return standard
    try {
      const queried = await options.queryPaperSizes(queue)
      return {
        ...queried,
        defaultName: queried.defaultName ?? standard.defaultName,
      }
    } catch {
      return standard
    }
  })
  const emptySession = (path: string | null = null, untitled = false): PdfSession => ({
    path,
    grants: new Set(path ? [path] : []),
    untitled: new Set(path && untitled ? [path] : []),
    dirty: false,
    certificates:new Map(),
    snapshots:new Map(),
    printFiles: new Set(),
  })
  const clearSnapshots=(session:PdfSession)=>{
    session.snapshots.clear()
    void session.snapshotDir?.then(dir=>rm(dir,{recursive:true,force:true})).catch(()=>undefined)
    session.snapshotDir=undefined
  }
  const forget = (context: ApiContext) => {
    const key = rendererStateKey(context)
    if (!key) return
    saveAsWaiters.get(key)?.(false)
    const session = sessions.get(key)
    if(session){session.certificates.clear();clearSnapshots(session)}
    sessions.delete(key)
    void session?.printDirectory
      ?.then((dir) => rm(dir, { recursive: true, force: true }))
      .catch(() => undefined)
    opening.delete(key)
  }
  let signatureQueue: Promise<unknown> = Promise.resolve()
  const withSignatures = <T>(
    operation: (entries: Awaited<ReturnType<typeof loadSignatures>>) => Promise<T>,
  ) => {
    const next = signatureQueue
      .catch(() => undefined)
      .then(async () =>
        operation(await loadSignatures(join(options.userDataDir, 'pdf-signatures.json'))),
      )
    signatureQueue = next
    return next
  }
  const sessionFor = async (context: ApiContext): Promise<{ key: string; session: PdfSession }> => {
    const key = rendererStateKey(context)
    if (!key) throw new ApiError('invalid-argument', 'PDF requires a renderer or session identity.')
    if (context.signal?.aborted) throw new ApiError('permission-denied', 'PDF session has closed.')
    if (context.signal && !observedSignals.has(context.signal)) {
      observedSignals.add(context.signal)
      context.signal.addEventListener('abort', () => forget(context), { once: true })
    }
    let session = sessions.get(key)
    if(!session && context.transport==='electron')throw new ApiError('permission-denied','pdf: sender is not a registered PDF view')
    if (!session) {
      let pending = opening.get(key)
      if (!pending) {
        pending = (async () => {
          const state = urlState(context)
          let initial = emptySession()
          if (state.path) {
            const info = await stat(state.path).catch(() => null)
            if (!info?.isFile()) throw new ApiError('not-found', 'PDF file does not exist.')
            initial = emptySession(state.path)
          } else if (state.isNew) {
            const path = await createBlankPdfFile(
              core.paths.newFileFolder(context) ?? options.defaultSaveDir(),
              'Untitled.pdf',
            )
            initial = emptySession(path, true)
          }
          if (context.signal?.aborted)
            throw new ApiError('permission-denied', 'PDF session has closed.')
          initial.context=context
          sessions.set(key, initial)
          return initial
        })().finally(() => opening.delete(key))
        opening.set(key, pending)
      }
      session = await pending
    }
    return { key, session }
  }
  const current=(context:ApiContext)=>sessions.get(rendererStateKey(context)??'')
  const replaceDocument=(context:ApiContext,target:string,redacted=false)=>{
    const session=current(context)
    if(!session)return
    clearSnapshots(session)
    session.officeGeneration=(session.officeGeneration??0)+1
    session.officeTarget=undefined
    session.officeFormat=undefined
    session.grants=new Set([target])
    session.untitled.clear()
    session.path=target
    session.redactionPath=redacted?target:undefined
    session.dirty=false
    try{options.onDocumentReplaced?.(context,target)}catch(error){console.warn('[pdf] document replacement hook failed',error)}
  }
  registerPdfCertificates(core,options,{
    session:async context=>(await sessionFor(context)).session,current,replace:replaceDocument,
  })
  const authorize = async (context: ApiContext, value: unknown) => {
    const state = await sessionFor(context)
    if (typeof value !== 'string' || !state.session.grants.has(value))
      throw new ApiError('permission-denied', 'pdf: path not granted to this view')
    return { ...state, path: value }
  }
  const imposeFor = async (context: ApiContext, raw: unknown) => {
    const request = raw as { path?: unknown; pages?: unknown; layout?: unknown } | null
    const state = await authorize(context, request?.path)
    const pages = request?.pages
    if (pages !== undefined && (
      !Array.isArray(pages) || pages.length === 0 || pages.length > 100_000 ||
      !pages.every((page: unknown) => typeof page === 'number' && Number.isSafeInteger(page) && page >= 1)
    )) throw new ApiError('invalid-argument', 'Invalid page selection.')
    const bytes = await imposePrintFile(state.path, pages, sanitizePrintLayout(request?.layout))
    if (context.signal?.aborted || sessions.get(state.key) !== state.session)
      throw new ApiError('permission-denied', 'PDF session has closed.')
    return { ...state, bytes }
  }
  const chooseOpen = async (context: ApiContext, title: string): Promise<string | null> => {
    const result = await context.dialog?.showOpenDialog({
      title,
      filters: [{ name: 'PDF documents', extensions: ['pdf'] }],
    })
    const path = result && !result.canceled ? result.filePaths[0] : undefined
    if (!path || !(await stat(path).catch(() => null))?.isFile()) return null
    return path
  }
  const chooseSave = async (
    context: ApiContext,
    title: string,
    defaultPath: string,
  ): Promise<string | null> => {
    const result = await context.dialog?.showSaveDialog({
      title,
      defaultPath,
      filters: [{ name: 'PDF document', extensions: ['pdf'] }],
    })
    const path = result && !result.canceled ? result.filePath : undefined
    if (!path) return null
    const target = path.toLowerCase().endsWith('.pdf') ? path : path + '.pdf'
    return target
  }
  const readFileFor = async (context: ApiContext, value: unknown) =>
    readFile((await authorize(context, value)).path)
  const resolveSaveAs = (context: ApiContext, ok: boolean) => {
    const key = rendererStateKey(context)
    if (key) saveAsWaiters.get(key)?.(ok)
  }
  const requestSaveAs = async (context: ApiContext, targetPath: string): Promise<boolean> => {
    const { key, session } = await sessionFor(context)
    if (!context.emit || context.signal?.aborted || session.signing || saveAsWaiters.has(key)) return false
    session.saveAsTarget = targetPath
    return new Promise<boolean>((resolveResult) => {
      const finish = (ok: boolean) => {
        clearTimeout(timer)
        context.signal?.removeEventListener('abort', onAbort)
        saveAsWaiters.delete(key)
        session.saveAsTarget = undefined
        resolveResult(ok)
      }
      const onAbort = () => finish(false)
      const timer = setTimeout(onAbort, 600_000)
      timer.unref?.()
      saveAsWaiters.set(key, finish)
      context.signal?.addEventListener('abort', onAbort, { once: true })
      try {
        context.emit?.('pdf:save-as-request', targetPath)
      } catch {
        finish(false)
      }
    })
  }

  const saveAs = async (context: ApiContext, path: unknown, redaction: boolean) => {
    const { session } = await authorize(context, path)
    if (!context.emit || session.signing || session.saveAsTarget || session.saveAsInFlight) return false
    session.saveAsInFlight = true
    context.emit('pdf:save-as-flow', true)
    try {
      let target: string | null = null
      if (redaction && session.redactionPath === path) target = path as string
      else {
        const source = path as string
        const name = redaction
          ? basename(source).replace(/\.pdf$/i, '') + '-redacted.pdf'
          : basename(source)
        target = await chooseSave(
          context,
          redaction ? 'Save redacted PDF copy' : 'Save PDF as',
          join(dirname(source), name),
        )
        if (!target || (await isSamePdfFile(source, target))) return false
      }
      return await requestSaveAs(context, target)
    } finally {
      session.saveAsInFlight = false
      context.emit('pdf:save-as-flow', false)
    }
  }
  core.register('pdf:request-save-as', (path, context) => saveAs(context, path, false))
  core.register('pdf:request-redaction-copy', (path, context) => saveAs(context, path, true))
  core.register('pdf:save-as-result', (ok, context) => resolveSaveAs(context, ok === true))
  core.register('pdf:dirty-changed', async (dirty, context) => {
    const session = current(context) ?? (await sessionFor(context)).session
    session.dirty = dirty === true
  })

  core.register(
    'pdf:consume-pending',
    (_params,context)=>context.transport==='electron'?current(context)?.path??null:sessionFor(context).then(({session})=>session.path),
  )
  core.register(
    'pdf:read-file',
    async (path, context) => new Uint8Array(await readFileFor(context, path)),
  )
  const convertOfficeBytes: PdfRuntimeService['convertOfficeBytes'] = async (
    context,
    raw,
    onProgress,
  ) => {
    const request = raw as Partial<PdfOfficeConvertRequest> | null
    if (
      !request ||
      typeof request.path !== 'string' ||
      !isPdfOfficeFormat(request.format) ||
      (request.password !== undefined && typeof request.password !== 'string')
    ) {
      throw new ApiError('invalid-argument', 'Invalid PDF Office conversion request.')
    }
    const { path } = await authorize(context, request.path)
    const info = await stat(path)
    if (info.size > 200 * 1024 * 1024)
      throw new ApiError('invalid-argument', 'PDF exceeds the 200MB conversion limit.')
    const bytes = new Uint8Array(await readFile(path))
    return (options.officeConverter ?? convertPdfOfficeBytes)(
      bytes,
      request.format,
      request.password,
      {
        ...options.officeConversion,
        onProgress: (page, total) => {
          options.officeConversion?.onProgress?.(page, total)
          options.onOfficeConversionProgress?.(context, page, total)
          onProgress?.(page, total)
        },
      },
    )
  }
  core.register('pdf:convert-office-bytes', (request, context) =>
    convertOfficeBytes(context, request),
  )
  core.register('pdf:convert-office', async (raw, context):Promise<PdfOfficeRunResult> => {
    const input = typeof raw === 'string' ? {format:raw} : raw
    if (!input || !isPdfOfficeFormat(input.format) ||
        (input.password !== undefined && typeof input.password !== 'string') ||
        (input.targetPath !== undefined && typeof input.targetPath !== 'string')) {
      return {ok:false,error:'Invalid PDF conversion request.'}
    }
    const {format}=input
    const {session}=await sessionFor(context)
    const source=session.path
    if (!source) throw new ApiError('not-found','No PDF is open for conversion.')
    const canceled = {ok:false,canceled:true} as const
    if(session.signing || session.officeInFlight || (session.officeTarget && !input.targetPath)) {
      options.onOfficeBusy?.(context)
      return {ok:false,error:'A PDF conversion is already running in this session.'}
    }
    if(input.targetPath && (session.officeTarget!==input.targetPath || session.officeFormat!==format)) {
      throw new ApiError('permission-denied','PDF conversion target is not authorized for this session.')
    }
    const generation=session.officeGeneration??0
    const isCurrent=()=>current(context)===session && session.path===source && !context.signal?.aborted && (session.officeGeneration??0)===generation
    session.officeInFlight=true
    let host:PdfOfficeHost|undefined
    let retryPending=false
    try {
      if(context.transport==='electron' && options.officeHost) {
        host=options.officeHost(context,format,source)??undefined
        if(!host || !(await host.flush()) || !isCurrent())return canceled
      }
      await authorize(context,source)
      let target=input.targetPath
      if(!target){
        const defaultPath=join(dirname(source),defaultPdfOfficeName(source,format))
        const picked=host ? await host.pick(defaultPath) : await context.dialog?.showSaveDialog({
          title:'Convert PDF',defaultPath,filters:[{name:format.toUpperCase(), extensions:[format]}],
        })
        if(!picked || picked.canceled || !picked.filePath || !isCurrent())return canceled
        target=picked.filePath.toLowerCase().endsWith('.'+format)?picked.filePath:picked.filePath+'.'+format
        if(host && !(await host.prepareTarget(target)))return canceled
        session.officeTarget=target
        session.officeFormat=format
      }
      let password=input.password
      while(isCurrent()){
        const result=await convertOfficeBytes(context,{path:source,format,password},host?.progress)
        if(!isCurrent() || session.officeTarget!==target)return canceled
        if(!result.ok){
          if(result.errorCode==='password-required'){
            if(!host){retryPending=true;return {...result,targetPath:target}}
            const answer=await host.password(password!==undefined)
            if(answer===null)return canceled
            password=answer
            continue
          }
          host?.failure(result.error,result.errorCode)
          return result
        }
        await atomicWriteFile(target,result.bytes)
        if(isCurrent()){
          try {
            if(host)await host.completed(target,officeNotice(result))
            else await context.openFile?.(target)
          }catch(error){console.warn('[pdf] Could not open converted document',error)}
        }
        return {ok:true,path:target,format,pages:result.pages,warnings:result.warnings,pageResults:result.pageResults,scannedDocument:result.scannedDocument}
      }
      return canceled
    }catch(error){
      if(!host)throw error
      const message=error instanceof Error?error.message:String(error)
      host.failure(message)
      return {ok:false,error:message}
    }finally{
      if(!retryPending){session.officeTarget=undefined;session.officeFormat=undefined}
      session.officeInFlight=false
      host?.finish()
    }
  })
  core.register('pdf:cancel-office-conversion', (raw, context) => {
    const key = rendererStateKey(context)
    const session = key ? sessions.get(key) : undefined
    if (session && typeof raw === 'string' && raw === session.officeTarget) {
      session.officeGeneration = (session.officeGeneration ?? 0) + 1
      session.officeTarget = undefined
      session.officeFormat = undefined
    }
  })
  core.register('pdf:read-file-chunk', async (params, context) => {
    const args = Array.isArray(params) ? params : []
    const { path } = await authorize(context, args[0])
    return readPdfFileChunk(path, args[1], args[2])
  })
  core.register('pdf:decrypt', async (params) => {
    const args = Array.isArray(params) ? params : []
    if (!(args[0] instanceof Uint8Array) || typeof args[1] !== 'string')
      return { ok: false, reason: 'pdf: malformed decrypt request' }
    try {
      const opened = await decryptDocument(args[0], args[1])
      return {
        ok: true,
        bytes: opened.bytes,
        permissions: opened.permissions,
        neededPassword: opened.neededPassword,
        unlockedAs: opened.unlockedAs,
      }
    } catch (error) {
      if (error instanceof WrongPasswordError) return { ok: false, reason: 'wrong-password' }
      if (error instanceof CertificateEncryptionError)
        return { ok: false, reason: 'certificate-encryption' }
      return { ok: false, reason: errorText(error) }
    }
  })
  core.register('pdf:check-password', async (params, context) => {
    const args = Array.isArray(params) ? params : []
    if (typeof args[1] !== 'string') return { ok: false, reason: 'pdf: malformed decrypt request' }
    const result = (await core.invoke(
      'pdf:decrypt',
      [new Uint8Array(await readFileFor(context, args[0])), args[1]],
      context,
    )) as Record<string, unknown>
    if (!result.ok) return result
    const { bytes: _bytes, ...rest } = result
    return rest
  })
  core.register('pdf:file-has-xfa-marker', async (path, context) =>
    scanFile((await authorize(context, path)).path, 4, hasXfaMarker),
  )
  core.register('pdf:get-username', () => options.authorName())
  core.register('pdf:get-default-zoom', () => {
    const value = options.defaultZoom()
    return value === 'width' || value === 'last' || value === 'page' ? value : 'page'
  })
  core.register('pdf:pick-attachment-file', async (_params, context) => {
    const selection = await context.dialog?.showOpenDialog({
      title: 'Choose an attachment',
      properties: ['openFile'],
    })
    const path = selection && !selection.canceled ? selection.filePaths[0] : undefined
    if (!path) return { ok: false, cancelled: true }
    try {
      const bytes = await readFile(path)
      return { ok: true, name: basename(path), bytesBase64: bytes.toString('base64') }
    } catch (error) {
      return { ok: false, reason: errorText(error) }
    }
  })
  core.register('pdf:export-attachment', async (raw, context) => {
    const args = Array.isArray(raw) ? raw : [raw]
    const { path: sourcePath } = await authorize(context, args[0])
    const name = args[1]
    const bytesBase64 = args[2]
    if (
      typeof name !== 'string' ||
      typeof bytesBase64 !== 'string' ||
      bytesBase64.length > 256 * 1024 * 1024
    )
      return { ok: false, reason: 'Malformed attachment export request.' }
    const picked = await context.dialog?.showSaveDialog({
      title: 'Export attachment',
      defaultPath: join(dirname(sourcePath), basename(name)),
    })
    if (!picked || picked.canceled || !picked.filePath) return { ok: false, cancelled: true }
    try {
      await atomicWriteFile(picked.filePath, Buffer.from(bytesBase64, 'base64'))
      return { ok: true, targetPath: picked.filePath }
    } catch (error) {
      return { ok: false, reason: errorText(error) }
    }
  })
  core.register('pdf:is-untitled',(path,context)=>context.transport==='electron'?current(context)?.untitled.has(path)??false:authorize(context,path).then(({session})=>session.untitled.has(path)))
  core.register('pdf:auto-rename', (params, context) => {
    const args = Array.isArray(params) ? params : []
    const rename=(session?:PdfSession)=>{
    const oldPath = args[0] as string
    if(!session||session.path!==oldPath||session.signing||session.saveAsTarget||session.saveQueue)return {renamed:false}
    if (!session.untitled.has(oldPath) || typeof args[1] !== 'string') return { renamed: false }
    if (session.saveAsInFlight || session.officeInFlight)
      return { renamed: false }
    const result = autoRenamePdfFile(oldPath, args[1])
    if (!result.renamed) return result
    const nextPath = result.path
    session.grants.clear()
    session.grants.add(nextPath)
    session.untitled.delete(oldPath)
    session.path = nextPath
    if (session.redactionPath === oldPath) session.redactionPath = nextPath
    void core.paths.moved(oldPath, nextPath)
    try {
      options.onAutoRenamed?.(context, oldPath, nextPath)
    } catch (error) {
      console.warn('[pdf] auto-rename hook failed:', error)
    }
    return result
    }
    if(context.transport==='electron')return rename(current(context))
    return authorize(context,args[0]).then(({session})=>rename(session))
  })
  core.register('pdf:save', async (raw, context) => {
    let request = raw as SavePdfRequest
    if (!request || typeof request !== 'object')
      return { ok: false, error: 'Invalid PDF save request.' }
    const { session } = await sessionFor(context)
    if(session.signing)return {ok:false,error:'pdf: signing is in progress'}
    const save = async () => {
      if(!request.path || current(context)!==session||session.path!==request.path)return {ok:false,error:'pdf: path not granted to this view'}
      const path=request.path
      const target = typeof request.targetPath === 'string' ? request.targetPath : path
      if (target !== path && session.saveAsTarget !== target)
        return { ok: false, error: 'PDF save target is not granted to this session.' }
      try {
        if (request.redactions !== undefined) {
          const redactions = validateRedactionRegions(request.redactions)
          const applyingToCopy =
            target === path && session.redactionPath === path && session.saveAsTarget === path
          if (!applyingToCopy && (await isSamePdfFile(path, target)))
            return { ok: false, error: 'pdf: permanent redaction requires Save As copy' }
          const pending = [
            request.markups,
            request.annotDeletes,
            request.drawings,
            request.noteEdits,
            request.formValues,
            request.stamps,
            request.textEdits,
            request.textInserts,
            request.imageEdits,
            request.rotations,
            request.deletedPages,
            request.pageOrder,
            request.formFields,
            request.formWidgetEdits,
            request.blankPages,
          ]
          if (pending.some((edits) => edits?.length) || request.metadata || request.attachments)
            return { ok: false, error: 'pdf: save other pending edits before applying redactions' }
          request = { ...request, redactions }
        }
        const skipped = await savePdfToPath(path, target, request)
        if (request.redactions !== undefined) {
          replaceDocument(context,target,true)
        }
        if (target === path || request.redactions !== undefined) session.dirty = false
        return { ok: true, ...skipped }
      } catch (error) {
        return { ok: false, error: errorText(error) }
      }
    }
    const next = (session.saveQueue ?? Promise.resolve()).catch(() => undefined).then(save)
    session.saveQueue = next
    try{return await next}finally{if(session.saveQueue===next)session.saveQueue=undefined}
  })
  core.register('pdf:validate-text-edits', async (raw, context) => {
    const request = raw as { path?: unknown; edits?: unknown[]; probe?: boolean }
    const { path } = await authorize(context, request?.path)
    if (!Array.isArray(request.edits))
      throw new ApiError('invalid-argument', 'Invalid text edit request.')
    const { validateTextEdits } = await import('./text-edit')
    const firstPage = (request.edits[0] as { pageIndex?: unknown } | undefined)?.pageIndex
    if (
      Number.isInteger(firstPage) &&
      request.edits.every((edit) => (edit as { pageIndex?: unknown }).pageIndex === firstPage)
    ) {
      const { pageScopedSource } = await import('./page-extract')
      const source = await pageScopedSource(path, firstPage as number)
      return validateTextEdits(
        source.bytes,
        request.edits.map(
          (edit) =>
            ({
              ...(edit as object),
              pageIndex: source.pageIndex,
            }) as import('./shared/ipc').TextEditInput,
        ),
        request.probe === true,
      )
    }
    return validateTextEdits(
      new Uint8Array(await readFile(path)),
      request.edits as never[],
      request.probe === true,
    )
  })
  core.register('pdf:list-edit-fonts', async () => (await import('./text-edit')).listEditFonts())
  core.register('pdf:list-font-families', async () =>
    (await import('./text-edit')).listFontFamilies(),
  )
  core.register('pdf:can-draw-text', async (params) => {
    const args = Array.isArray(params) ? params : []
    return (await import('./text-edit')).canDrawText(
      String(args[0] ?? ''),
      String(args[1] ?? ''),
      args[2] === true,
      args[3] === true,
    )
  })
  core.register('pdf:list-page-images', async (path, context) =>
    (await import('./image-edit')).listPageImages(new Uint8Array(await readFileFor(context, path))),
  )
  core.register('pdf:list-static-form-fills', async (path, context) =>
    readStaticFormFillsAt((await authorize(context, path)).path),
  )
  core.register('pdf:survey-pages', async (path, context) =>
    (await import('./page-survey')).surveyPages((await authorize(context, path)).path),
  )
  core.register('pdf:list-digital-signatures', async (path, context) => {
    const { path: authorizedPath } = await authorize(context, path)
    try {
      return await readPdfSignaturesAt(authorizedPath)
    } catch {
      return []
    }
  })
  core.register('pdf:compare-read-pdf', async (_params, context) => {
    const picked = await chooseOpen(context, 'Choose a PDF to compare')
    if (!picked) return { ok: false, canceled: true }
    try {
      const document = await readPdfText(new Uint8Array(await readFile(picked)))
      return {
        ok: true,
        name: basename(picked),
        pageCount: document.pageCount,
        pages: document.pages.map((page) => page.text),
      }
    } catch (error) {
      return { ok: false, reason: errorText(error) }
    }
  })
  core.register('pdf:compare-read-open', async (raw, context) => {
    const args = Array.isArray(raw) ? raw : [raw]
    const { path } = await authorize(context, args[0])
    try {
      const password = typeof args[1] === 'string' ? args[1] : undefined
      const document = await readPdfText(new Uint8Array(await readFile(path)), { password })
      return {
        ok: true,
        name: basename(path),
        pageCount: document.pageCount,
        pages: document.pages.map((page) => page.text),
      }
    } catch (error) {
      return { ok: false, reason: errorText(error) }
    }
  })
  core.register('pdf:collect-garbage', () => undefined)
  core.register('pdf:ocr-page', async (png) => {
    if (typeof png !== 'string' || png.length === 0 || png.length > 64 * 1024 * 1024) return []
    return options.ocrPage ? options.ocrPage(png) : null
  })
  core.register('pdf:export-images', async (raw, context):Promise<Pdf.ExportImagesResult>=> {
    const request = raw as {
      images?: unknown
      pageNumbers?: unknown
      baseName?: unknown
      format?: unknown
    }
    const images = request?.images
    const pageNumbers = request?.pageNumbers
    if (
      !Array.isArray(images) ||
      images.length === 0 ||
      images.length > 1000 ||
      images.some((image) => typeof image !== 'string' || image.length > 64 * 1024 * 1024)
    )
      return { ok: false, error: 'Invalid image export request.' }
    if (!hasValidExportPageNumbers(pageNumbers, images.length))
      return { ok: false, error: 'pdf: invalid page numbers' }
    const selected = await context.dialog?.showOpenDialog({
      title: options.label?.('dlgExportImages')?? 'Export PDF pages as images',
      properties: ['openDirectory', 'createDirectory'],
    })
    const dir = selected && !selected.canceled ? selected.filePaths[0] : undefined
    if (!dir) return { ok: true, canceled: true }
    try {
      const ext = request.format === 'jpg' ? 'jpg' : 'png'
      const paths = buildExportImagePaths(dir, request.baseName, pageNumbers, ext)
      for (let index = 0; index < images.length; index++)
        await atomicWriteFile(paths[index]!, Buffer.from(images[index] as string, 'base64'))
      if(paths[0])options.revealFile?.(context,paths[0])
      return { ok: true, savedDir: dir, count: images.length }
    } catch (error) {
      return { ok: false, error: errorText(error) }
    }
  })
  core.register('pdf:list-signatures', () => withSignatures(async (entries) => entries))
  core.register('pdf:add-signature', (data) =>
    withSignatures(async (entries) => {
      if (!isSignatureData(data)) return entries
      const next = addSignature(entries, data)
      await saveSignatures(join(options.userDataDir, 'pdf-signatures.json'), next)
      return next
    }),
  )
  core.register('pdf:remove-signature', (id) =>
    withSignatures(async (entries) => {
      if (typeof id !== 'string') return entries
      const next = removeSignature(entries, id)
      if (next.length !== entries.length)
        await saveSignatures(join(options.userDataDir, 'pdf-signatures.json'), next)
      return next
    }),
  )
  core.register('pdf:save-imposed-pdf', async (raw, context) => {
    try {
      const { bytes } = await imposeFor(context, raw)
      const request = raw as { suggestedName?: unknown }
      const name = typeof request.suggestedName === 'string' ? request.suggestedName : 'print-layout'
      const target = uniqueGeneratedPdfPath(
        options.defaultSaveDir(),
        cleanName(name.replace(/\.pdf$/i, '')) + '.pdf',
      )
      await atomicWriteFile(target, Buffer.from(bytes))
      return { ok: true, savedPath: target }
    } catch (error) {
      return { ok: false, error: errorText(error) }
    }
  })
  core.register('pdf:impose-print', async (raw, context) => {
    try {
      const { key, session, bytes } = await imposeFor(context, raw)
      const root = join(options.userDataDir, 'pdf-print-sheets')
      const directory = (session.printDirectory ??= mkdir(root, { recursive: true })
        .then(() => mkdtemp(join(root, 'session-')))
        .catch((error: unknown) => {
          session.printDirectory = undefined
          throw error
        }))
      const target = join(await directory, 'sheets-' + randomUUID() + '.pdf')
      if (context.signal?.aborted || sessions.get(key) !== session)
        throw new ApiError('permission-denied', 'PDF session has closed.')
      await writeFile(target, bytes, { flag: 'wx' })
      if (context.signal?.aborted || sessions.get(key) !== session) {
        await rm(target, { force: true }).catch(() => undefined)
        throw new ApiError('permission-denied', 'PDF session has closed.')
      }
      session.printFiles.add(target)
      session.grants.add(target)
      return { ok: true as const, path: target }
    } catch (error) {
      return { ok: false as const, error: errorText(error) }
    }
  })
  core.register('pdf:release-print-sheets', async (raw, context) => {
    if (typeof raw !== 'string') return
    const { session } = await sessionFor(context)
    if (!session.printFiles.delete(raw)) return
    session.grants.delete(raw)
    await rm(raw, { force: true }).catch(() => undefined)
  })
  core.register('pdf:page-image-png', async (raw, context) => {
    const request = raw as { path?: unknown; pageIndex?: unknown; rect?: unknown; scale?: unknown }
    const { path } = await authorize(context, request.path)
    if (!Number.isInteger(request.pageIndex) || !Array.isArray(request.rect))
      throw new ApiError('invalid-argument', 'Invalid PDF image request.')
    const { pageScopedSource } = await import('./page-extract')
    const source = await pageScopedSource(path, request.pageIndex as number)
    return (await import('./image-edit')).renderImagePng(
      source.bytes,
      source.pageIndex,
      request.rect as [number, number, number, number],
      typeof request.scale === 'number' ? request.scale : 1,
    )
  })
  core.register('pdf:page-preview-png', async (raw, context) => {
    const request = raw as Record<string, unknown> & { path?: unknown; pageIndex?: unknown }
    const { path } = await authorize(context, request.path)
    const { pageScopedSource } = await import('./page-extract')
    const source = await pageScopedSource(path, request.pageIndex as number)
    const { path: _path, ...preview } = request
    return (await import('./image-edit')).renderPagePreviewPng(source.bytes, {
      ...preview,
      pageIndex: source.pageIndex,
    } as never)
  })
  async function generated(context: ApiContext, title: string, bytes: Uint8Array) {
    const savedPath = uniqueGeneratedPdfPath(options.defaultSaveDir(), title)
    await atomicWriteFile(savedPath, bytes)
    try {
      if (!(await options.onGeneratedPdf?.(context,savedPath))) await context.openFile?.(savedPath)
    } catch (error) { console.warn('[pdf] Could not open generated PDF',error) }
    return {ok:true as const,savedPath}
  }
  core.register('pdf:extract-pages', async (request, context):Promise<Pdf.ExtractPagesResult>=> {
    const {path}=await authorize(context,request?.path)
    if (!Array.isArray(request.pages) || !request.pages.length) return {ok:false,error:'Invalid page selection.'}
    try {
      return await generated(context,request.suggestedName || 'pages.pdf',await extractPagesBytes(new Uint8Array(await readFile(path)), request.pages))
    } catch(error){return {ok:false,error:errorText(error)}}
  })
  core.register('pdf:insert-pdf', async (request,context):Promise<Pdf.InsertPdfResult>=> {
    const {path}=await authorize(context,request?.path)
    const sourcePath=await chooseOpen(context,options.label?.('dlgInsert') ?? 'Choose a PDF to import')
    if(!sourcePath)return {ok:true,canceled:true}
    try {
      const src=await loadPdfFile(sourcePath)
      const insertedCount=await editPdfFile(path,doc=>insertPdfIn(doc,src,request.afterPageIndex ?? -1))
      return {ok:true,insertedCount}
    }catch(error){return {ok:false,error:errorText(error)}}
  })
  core.register('pdf:reduce-file-size', async (raw,context)=>{
    const {path}=await authorize(context,raw)
    try{
      const targetPath=await chooseSave(context,'Reduce file size',join(dirname(path),basename(path).replace(/\.pdf$/i,'')+'-small.pdf'))
      if(!targetPath||await isSamePdfFile(path,targetPath))return {ok:false,canceled:true}
      const bytes=await readFile(path)
      const doc=await PDFDocument.load(new Uint8Array(bytes),{updateMetadata:false})
      const result=shrinkDocument(doc)
      const after=await doc.save({useObjectStreams:true})
      if(after.length<bytes.length)await writePdfAtomically(targetPath,after)
      return {ok:true,targetPath,...result,bytesBefore:bytes.length,bytesAfter:after.length}
    }catch(error){return {ok:false,error:errorText(error)}}
  })
  core.register('pdf:insert-blank-page',async(request,context):Promise<Pdf.InsertBlankPageResult>=>{
    const {path}=await authorize(context,request?.path)
    try{
      const bytes=await insertBlankPageBytes(new Uint8Array(await readFile(path)),request.afterPageIndex ?? -1)
      await writePdfAtomically(path,bytes)
      return {ok:true}
    }catch(error){return {ok:false,error:errorText(error)}}
  })
  core.register('pdf:split-pdf', async(request,context):Promise<Pdf.SplitPdfResult>=>{
    const {path}=await authorize(context,request?.path)
    if(!Number.isSafeInteger(request.chunkSize)||request.chunkSize<1)return {ok:false,error:'Invalid chunk size.'}
    const picked=await context.dialog?.showOpenDialog({title:options.label?.('dlgSplit')??'Choose output folder',properties:['openDirectory','createDirectory']})
    const savedDir=picked?.filePaths[0]
    if(!picked||picked.canceled||!savedDir)return {ok:true,canceled:true}
    try{
      const parts=await splitPdfBytes(new Uint8Array(await readFile(path)),request.chunkSize)
      const base=cleanName(request.baseName || 'split')
      const paths=parts.map((_,index)=>join(savedDir,base+'-'+(index+1)+'.pdf'))
      for(const output of paths)if(await isSamePdfFile(path,output))return {ok:false,error:'Split output would overwrite the source PDF.'}
      for(const [i,bytes] of parts.entries())await atomicWriteFile(paths[i]!,bytes)
      if(paths[0]) options.revealFile?.(context,paths[0])
      return {ok:true,savedDir,count:parts.length}
    }catch(error){return {ok:false,error:errorText(error)}}
  })
  core.register('pdf:merge-pdf', async (raw, context):Promise<Pdf.MergePdfResult>=> {
    const request = (raw ?? {}) as { path?: unknown; suggestedName?: string }
    const { path } = await authorize(context, request.path)
    const labels = options.mergeDialogLabels?.() ?? {
      title: 'Choose PDFs to Merge',
      filter: 'PDF documents',
    }
    const picked = await (options.pickMergeFiles
      ? options.pickMergeFiles(context)
      : context.dialog?.showOpenDialog({
          title: labels.title,
          properties: ['openFile', 'multiSelections'],
          filters: [{ name: labels.filter, extensions: ['pdf'] }],
        }))
    const paths = Array.isArray(picked)
      ? picked
      : picked && !picked.canceled
        ? picked.filePaths
        : []
    if (!paths.length) return { ok: true, canceled: true }
    const inputs = await readMergeInputs(path, paths)
    const output = uniqueGeneratedPdfPath(
      options.defaultSaveDir(),
      cleanName(request.suggestedName ?? 'Merged.pdf'),
    )
    const merged = await mergePdfBytes(inputs.base, inputs.others)
    await atomicWriteFile(output, Buffer.from(merged.merged))
    if (!(await options.onGeneratedPdf?.(context, output))) await context.openFile?.(output)
    return { ok: true, savedPath: output, appendedCount: merged.appended }
  })
  core.register('pdf:merge-pages', async (request, context):Promise<Pdf.MergePagesResult>=> {
      const { path, perSheet, direction, separator, suggestedName } = request ?? {}
      await authorize(context,path)
      if (!Number.isInteger(perSheet) || perSheet < 2 || perSheet > 16) {
        return { ok: false, error: 'pdf: pages-per-sheet must be 2-16' }
      }
      try {
        const bytes = await mergePagesBytes(new Uint8Array(await readFile(path)), {
          perSheet,
          direction: direction === 'horizontal' ? 'horizontal' : 'vertical',
          separator: separator === true,
        })
        return await generated(context,suggestedName || 'merged-pages.pdf', bytes)
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
  })
  core.register('pdf:replace-pages', async (request, context):Promise<Pdf.ReplacePagesResult>=> {
      const { path, pages } = request ?? {}
      await authorize(context,path)
      if (
        !Array.isArray(pages) ||
        pages.length === 0
      ) {
        return { ok: false, error: 'pdf: invalid page selection' }
      }
      const other=await chooseOpen(context,options.label?.('dlgReplace')??'Choose a replacement PDF')
      if(!other) return { ok: true, canceled: true }
      try {
        const src = await loadPdfFile(other)
        const { removed, inserted } = await editPdfFile(path, (doc) =>
          replacePagesIn(doc, src, pages),
        )
        return { ok: true, removed, inserted }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
  })
  core.register('pdf:set-page-size', async (request, context):Promise<Pdf.SetPageSizeResult>=> {
      const { path, width, height } = request ?? {}
      await authorize(context,path)
      if (!(Number.isFinite(width) && width > 0 && Number.isFinite(height) && height > 0)) {
        return { ok: false, error: 'pdf: invalid page size' }
      }
      try {
        await editPdfFile(path, (doc) => setPageSizeIn(doc, width, height))
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
  })
  core.register('pdf:split-pages', async (request, context):Promise<Pdf.SplitPagesResult>=> {
      const { path, perPage, suggestedName } = request ?? {}
      await authorize(context,path)
      if (perPage !== 2 && perPage !== 4 && perPage !== 9) {
        return { ok: false, error: 'pdf: unsupported split grid' }
      }
      try {
        const bytes = await splitPagesBytes(new Uint8Array(await readFile(path)), perPage)
        return await generated(context,suggestedName || 'split-pages.pdf', bytes)
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
  })
  core.register('pdf:crop-pages', async (request, context):Promise<Pdf.CropPagesResult>=> {
      const { path, pages, rect } = request ?? {}
      await authorize(context,path)
      if (
        !Array.isArray(pages) ||
        pages.length === 0 ||
        !rect
      ) {
        return { ok: false, error: 'pdf: invalid page selection' }
      }
      try {
        await editPdfFile(path, (doc) => cropPagesIn(doc, pages, rect))
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
  })
  core.register('pdf:snapshot-file',async(raw,context):Promise<Pdf.SnapshotFileResult>=>{
    const {path,key,session}=await authorize(context,raw)
    try{
      if(path!==session.path)throw new Error('Only the active PDF can be snapshotted.')
      session.snapshotDir??=(async()=>{
        const root=join(options.userDataDir,'pdf-undo')
        await mkdir(root,{recursive:true})
        return mkdtemp(join(root,'session-'))
      })()
      const snapshot=randomUUID()
      const file=join(await session.snapshotDir,snapshot+'.pdf')
      await copyFile(path,file,fsConstants.COPYFILE_FICLONE)
      if(sessions.get(key)!==session||session.path!==path){
        await rm(file,{force:true})
        throw new Error('PDF session changed.')
      }
      session.snapshots.set(snapshot,file)
      return {ok:true,snapshot}
    }catch(error){return {ok:false,error:errorText(error)}}
  })
  core.register('pdf:restore-file',async(request,context):Promise<Pdf.RestoreFileResult>=>{
    const {session,path}=await authorize(context,request?.path)
    const file=session.snapshots.get(request.snapshot)
    if(!file||path!==session.path)return {ok:false,error:'Invalid PDF snapshot.'}
    try{
      await atomicCopyFile(file,path)
      return {ok:true}
    }catch(error){return {ok:false,error:errorText(error)}}
  })
  core.register('pdf:drop-snapshots',async(ids,context)=>{
    if(!Array.isArray(ids))return
    const {session}=await sessionFor(context)
    for(const id of ids){
      const file=session.snapshots.get(id)
      if(!file)continue
      session.snapshots.delete(id)
      await rm(file,{force:true}).catch(()=>undefined)
    }
  })
  core.register('pdf:create-document',async(request,context)=>{
    if(context.transport==='electron'&&!current(context))return {ok:false,error:'pdf: sender is not a registered PDF view'}
    const parsed=parseCreateDocumentRequest(request)
    if(!parsed)return {ok:false,error:'pdf: invalid create-document request'}
    return options.createDocument?options.createDocument(parsed):{ok:false,error:'Document creation is unavailable in this host.'}
  })
  core.register('pdf:generate-image', async (raw, context) => {
    const { session } = await sessionFor(context)
    const { generateImageTool, documentMediaRoots } = await import('@genoffice/ai-search')
    const request = raw as { prompt?: unknown; aspectRatio?: unknown }
    const path = session.path
    return generateImageTool(
      join(options.userDataDir, 'app-settings.json'),
      {
        prompt: typeof request?.prompt === 'string' ? request.prompt : '',
        aspectRatio: typeof request?.aspectRatio === 'string' ? request.aspectRatio : undefined,
      },
      { mediaRoots: documentMediaRoots(path ?? undefined, options.userDataDir) },
    )
  })

  function renameSession(session:PdfSession,oldPath:string,newPath:string){
      if (session.path === oldPath) {
        session.path=newPath
        session.officeGeneration=(session.officeGeneration??0)+1
        session.officeTarget=undefined
        session.officeFormat=undefined
      }
      if (session.redactionPath === oldPath) session.redactionPath = newPath
      if (session.saveAsTarget === oldPath) session.saveAsTarget = newPath
      if (session.grants.delete(oldPath)) session.grants.add(newPath)
      if (session.untitled.delete(oldPath)) session.untitled.add(newPath)
  }
  core.paths.observe(function* (){
    for(const session of sessions.values()){
      const {context,path}=session
      if(!path||!context||context.transport==='electron')continue
      yield {path,move:(target:string)=>{
        renameSession(session,path,target)
        context.emit?.('pdf:file-renamed',target)
      }}
    }
  })
  return {
    track: (context, path, untitled) => {
      const key = rendererStateKey(context)
      if (key) sessions.set(key, emptySession(path ?? null, untitled))
    },
    forget,
    canRead:(context,path)=>current(context)?.grants.has(path)===true,
    imposePrintBytes: async (context, request) => (await imposeFor(context, request)).bytes,
    releaseCertificate:(context,id)=>{core.invokeSync('pdf:release-certificate',id,context)},
    requestSaveAs,
    resolveSaveAs,
    convertOfficeBytes,
    isDirty: (context) => sessions.get(rendererStateKey(context) ?? '')?.dirty === true,
    setDirty: async (context, dirty) => {
      const session=current(context)??(await sessionFor(context)).session
      session.dirty = dirty
    },
    fileRenamed: (context, oldPath, newPath) => {
      const session = sessions.get(rendererStateKey(context) ?? '')
      if (!session) return
      renameSession(session,oldPath,newPath)
    },
  }
}
