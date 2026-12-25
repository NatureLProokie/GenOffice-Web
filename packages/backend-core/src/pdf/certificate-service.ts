import {randomUUID} from 'node:crypto'
import {readFile,stat} from 'node:fs/promises'
import {basename,dirname,join} from 'node:path'
import type {ApiContext} from '@genoffice/api-contract'
import type {CertificateErrorCode,CertificateInfo,InspectCertificateResult,ListSystemCertificatesResult,SignWithCertificateRequest,SignWithCertificateResult,SignaturePosition} from '@genoffice/api-contract/pdf-editing'
import type {BackendCore} from '../core'
import type {PdfRuntimeOptions} from './runtime-service'
import { SignError, openCertificate, openExternalCertificate, signPdf } from './pdf-sign'
import type { ExternalSigner, SignPdfOptions } from './pdf-sign'
import { SystemStoreError } from './system-certificates'
import type { SystemCertificateRef, SystemIdentity } from './system-certificates'
import {isSamePdfFile} from './file-identity'
import {writePdfAtomically} from './atomic-write'
/** Certificate files the user picked in this view, by opaque id; the renderer never learns the path */
type CertEntry =
  | { kind: 'file'; path: string }
  | { kind: 'system'; ref: SystemCertificateRef; identity?: SystemIdentity }
export type Certificates=Map<string,CertEntry>

function rememberCert(entries:Certificates, entry: CertEntry):string{
 const id=randomUUID()
 entries.set(id,entry)
 return id
}

/** A system identity is exported once per use and its key material dropped as soon as it is done */
function releaseCertEntry(entry: CertEntry | undefined): void {
  if (entry?.kind === 'system') delete entry.identity
}

/** What signs: PKCS#12 bytes with their password, or an OS store that signs in place */
type CertMaterial =
  { kind: 'p12'; p12: Uint8Array; password: string } | { kind: 'in-place'; signer: ExternalSigner }

async function certMaterial(
  entry: CertEntry,
  password: string,
  store: PdfRuntimeOptions['certificateStore'],
  storePassword?: string,
): Promise<CertMaterial> {
  if (entry.kind === 'file')
    return { kind: 'p12', p12: await readCertificateFile(entry.path), password }
  if(!store)throw new SystemStoreError('cert-store-unsupported')
  entry.identity ??= await store.openSystemSigner(entry.ref, storePassword)
  return entry.identity
}

/** Decrypt a PKCS#12 once, or read the chain an OS store reports; the key itself is never read for the latter */
function openMaterial(material: CertMaterial):
  | { ok: false; error: CertificateErrorCode }
  | {
      ok: true
      info: CertificateInfo[]
      sign: Pick<SignPdfOptions, 'loaded' | 'p12' | 'password' | 'external'>
    } {
  if (material.kind === 'in-place') {
    const opened = openExternalCertificate(material.signer)
    return opened.ok
      ? {
          ok: true,
          info: opened.info,
          sign: { external: { signer: material.signer, loaded: opened.loaded } },
        }
      : opened
  }
  const opened = openCertificate(material.p12, material.password)
  return opened.ok
    ? {
        ok: true,
        info: opened.info,
        sign: { loaded: opened.loaded, p12: material.p12, password: material.password },
      }
    : opened
}

const MAX_CERTIFICATE_FILE_BYTES = 4 * 1024 * 1024
const SIGNATURE_POSITIONS = new Set([
  'bottom-right',
  'bottom-left',
  'top-right',
  'top-left',
  'center',
])

async function readCertificateFile(path: string): Promise<Uint8Array> {
  if ((await stat(path)).size > MAX_CERTIFICATE_FILE_BYTES)
    throw new Error('certificate file too large')
  return new Uint8Array(await readFile(path))
}

/** Renderer input is untrusted: clamp and type-check everything that reaches the signer */
function parseSignOptions(request: SignWithCertificateRequest): {
  reason?: string
  location?: string
  contactInfo?: string
  certifyLevel?: 1 | 2 | 3
  visible?: {
    pageIndex: number
    position: SignaturePosition
    width: number
    height: number
    png: Uint8Array
  }
} | null {
  const text = (value: unknown): string | undefined =>
    typeof value === 'string' && value.trim() ? value.trim().slice(0, 500) : undefined
  const level = request.certifyLevel
  if (level !== undefined && level !== 1 && level !== 2 && level !== 3) return null
  const out: NonNullable<ReturnType<typeof parseSignOptions>> = {
    reason: text(request.reason),
    location: text(request.location),
    contactInfo: text(request.contactInfo),
    certifyLevel: level,
  }
  const v = request.visible
  if (v !== undefined) {
    if (
      !v ||
      !Number.isInteger(v.pageIndex) ||
      v.pageIndex < 0 ||
      !SIGNATURE_POSITIONS.has(v.position) ||
      !Number.isFinite(v.width) ||
      !Number.isFinite(v.height) ||
      v.width < 40 ||
      v.height < 20 ||
      v.width > 800 ||
      v.height > 800 ||
      typeof v.png !== 'string' ||
      v.png.length > 8 * 1024 * 1024
    ) {
      return null
    }
    out.visible = {
      pageIndex: v.pageIndex,
      position: v.position,
      width: v.width,
      height: v.height,
      png: new Uint8Array(Buffer.from(v.png, 'base64')),
    }
  }
  return out
}


interface SigningSession {
  certificates: Certificates
  path: string|null
  dirty: boolean
  saveAsInFlight?:boolean
  saveAsTarget?:string
  signing?:boolean
  saveQueue?:Promise<unknown>
  officeInFlight?:boolean
  officePickerPending?:boolean
  officeTarget?:string
}
export function registerPdfCertificates(core:BackendCore, options:PdfRuntimeOptions, support:{
  session(context:ApiContext):Promise<SigningSession>
  current(context:ApiContext):SigningSession|undefined
  replace(context:ApiContext,path:string):void
}){
 const store=options.certificateStore
 core.register('pdf:pick-certificate', async(_raw,ctx)=>{
    const session=await support.session(ctx)
    const picked=await ctx.dialog?.showOpenDialog({title:options.label?.('dlgPickCertificate')??'Choose signing certificate',properties:['openFile'], filters:[{name:options.label?.('filterCertificate')??'Certificate files',extensions:['p12','pfx']}]})
    const path=picked?.filePaths[0]
    if(!path||picked?.canceled||ctx.signal?.aborted||support.current(ctx)!==session)return null
    return {certId:rememberCert(session.certificates,{kind:'file',path}),fileName:basename(path)}
 })
 core.register('pdf:list-system-certificates',async(password,ctx):Promise<ListSystemCertificatesResult>=>{
    if(!store||ctx.transport!=='electron')return {issues:['platform-unsupported'],certs:[]}
    const session=await support.session(ctx)
    const listing=await store.listSystemCertificates(typeof password==='string'&&password?password:undefined)
    const entries=session.certificates
    for(const [id,entry] of entries)if(entry.kind==='system')entries.delete(id)
    return {issues:listing.issues,certs:listing.certs.map(({ref,label,commonName,issuerCommonName,validTo,expired})=>({certId:rememberCert(entries,{kind:'system',ref}),label,commonName,issuerCommonName,validTo,expired}))}
 })
 core.register('pdf:release-certificate',(id,ctx)=>{
    const entries=support.current(ctx)?.certificates
    releaseCertEntry(entries?.get(id))
    entries?.delete(id)
 })
 core.register('pdf:inspect-certificate',async(raw,ctx):Promise<InspectCertificateResult>=>{
    const [id,password,storePassword]=Array.isArray(raw)?raw:[]
    const session=await support.session(ctx)
    if(typeof id!=='string')return {ok:false,error:'cert-invalid'}
    const entry=session.certificates.get(id)
    if(!entry||typeof password!=='string')return {ok:false,error:'cert-invalid'}
    try{
      const material=await certMaterial(entry,password,store,typeof storePassword==='string'&&storePassword?storePassword:undefined)
      if(session.certificates.get(id)!==entry)return {ok:false,error:'cert-invalid'}
      const opened=openMaterial(material)
      return opened.ok?{ok:true,signer:opened.info[0]!,chain:opened.info}:opened
    }catch(error){return {ok:false,error:error instanceof SystemStoreError?error.code:'cert-invalid'}}
 })
 core.register('pdf:sign-with-certificate',async(request,ctx):Promise<SignWithCertificateResult>=>{
    const session=await support.session(ctx)
    const path=request?.path
    const fail=(message:string):SignWithCertificateResult=>({ok:false,error:'sign-failed',message:'pdf: '+message})
    if(!path||path!==session.path)return fail('path not granted to this view')
    const entry=session.certificates.get(request.certId)
    if(!entry||typeof request.password!=='string')return {ok:false,error:'cert-invalid'}
    const fields=parseSignOptions(request)
    if(!fields)return fail('invalid sign request')
    if(session.signing||session.saveAsInFlight||session.saveAsTarget||session.saveQueue||session.officeInFlight||session.officePickerPending||session.officeTarget)return fail('another save is in progress')
    if(session.dirty)return fail('save pending edits before signing')
    const valid=()=>!ctx.signal?.aborted&&support.current(ctx)===session&&session.path===path&&!session.dirty&&session.certificates.get(request.certId)===entry
    session.signing=true
    try{
      ctx.emit?.('pdf:save-as-flow',true)
      const material=await certMaterial(entry,request.password,store,typeof request.storePassword==='string'&&request.storePassword?request.storePassword:undefined)
      if(!valid())return {ok:false,cancelled:true}
      const opened=openMaterial(material)
      if(!opened.ok)return opened
      const picked=await ctx.dialog?.showSaveDialog({title:options.label?.('dlgSignedCopy')??'Save signed copy', defaultPath:join(dirname(path),basename(path).replace(/\.pdf$/i,'')+'-signed.pdf'),filters:[{name:options.label?.('filterPdf')??'PDF',extensions:['pdf']}]})
      const target=picked?.filePath
      if(!target||picked?.canceled||!valid()||await isSamePdfFile(path,target))return {ok:false,cancelled:true}
      const signed=await signPdf(new Uint8Array(await readFile(path)),{...opened.sign,...fields})
      if(!valid())return {ok:false,cancelled:true}
      await writePdfAtomically(target,signed)
      if(support.current(ctx)===session&&session.path===path)support.replace(ctx,target)
      return {ok:true,path:target}
    }catch(error){
      if(error instanceof SignError || error instanceof SystemStoreError)return {ok:false,error:error.code}
      return fail(error instanceof Error?error.message:String(error))
    }finally{
      releaseCertEntry(entry)
      session.signing=false
      ctx.emit?.('pdf:save-as-flow',false)
    }
 })
}
