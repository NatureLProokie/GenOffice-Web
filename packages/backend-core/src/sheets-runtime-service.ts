import {createWorkbookDrafts, forgetRecovery, readRecoveryIndex, recoveryPathFor} from './workbook-drafts'
import {sessionAfterRename} from './workbook-rename'
import { createHash, randomUUID } from 'node:crypto'
import { createReadStream } from 'node:fs'
import {
  copyFile,
  mkdir,
  mkdtemp,
  open,
  readFile,
  rename,
  rm,
  stat,
  writeFile,
} from 'node:fs/promises'
import { homedir, tmpdir } from 'node:os'
import { documentMediaRoots, generateImageTool } from '@genoffice/ai-search'
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path'
import { decryptOoxml, encryptOoxml, isCfbFile, isEncryptedOoxml } from '@genoffice/electron-utils/ooxml-encryption'
import type { ApiContext, WorkbookPdfRequest, WorkbookPdfResult } from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { XlsxSidecarClient } from './xlsx-sidecar-client'
import type { LibraryStore } from './library'
import { saveWorkbookViaSidecar } from '@genoffice/xlsx-gateway/gateway/xlsx-package-io'
import { decodeCsvBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import'
import { csvToXlsxBufferForOpen } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import {
  readArchiveEntriesText,
  readArchiveEntryText,
} from '@genoffice/xlsx-gateway/gateway/xlsx-package-io'
import { parsePivotDefinition } from '@genoffice/xlsx-gateway/gateway/xlsx-pivot'
import { parseSlicerState } from '@genoffice/xlsx-gateway/gateway/xlsx-slicer'
import { listWorkbookQueries } from '@genoffice/xlsx-gateway/gateway/xlsx-connections'
import { refreshableQueriesOf } from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import { connectionSourceOf } from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import { fetchRemoteTable } from '@genoffice/electron-utils/remote-table'
import type { CellEdit, SheetStructuralOps } from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import type { SheetEditPlan } from '@genoffice/xlsx-gateway/gateway/xlsx-sheets'
import { atomicWriteFile } from './atomic-write'
import { WorkbookSaveTransferStore } from './workbook-save-transfers'
import { manifestNamesSchema, readWorkbookRedactionPart } from './workbook-redactions'
import { rendererStateKey } from './renderer-state-key'
import { joinPdfs } from './pdf-join'
import { runDocumentCreator, sanitizeGeneratedDocumentName } from './document-creation'
import { registerWorkbookPicker } from './workbook-picker'
import { API_METHODS, parseSlidesCreateDocumentRequest } from '@genoffice/api-contract'
import { safeExternalUrl } from '@genoffice/electron-utils/safe-external-url'

interface SheetsRuntimeServiceOptions {
  sidecarPath: string
  userDataDir: string
  defaultSaveDir?: () => string
  activateTab?: (context:ApiContext)=>void
  revealSource?: (context:ApiContext,path:string)=>void
  createDocument?: (request:unknown,context:ApiContext)=>Promise<unknown>
  onGeneratedFile?: (context: ApiContext, path: string) => void | Promise<void>
  csvSaveConfirmLabels?: () => {
    message: string
    detail: string
    continue: string
    keepXlsx: string
    cancel: string
  }
  language: () => string
  library: LibraryStore
  numberLocale?: () => string
  consumeNewBlank?: () => boolean
  hasQueuedWorkbook?: (senderId: number) => boolean
  consumeQueuedWorkbook?: (senderId: number) => string | null
  consumeHeadlessExport?: (senderId: number) => string | null
  isHeadlessExport?: (senderId: number) => boolean
  onFileOpened?: (context: ApiContext, path: string) => string | void | Promise<string | void>
  canReadLocalImage?: (context: ApiContext, path: string) => boolean
  canReadMergeSource?: (context: ApiContext, path: string) => boolean
  canWriteSaveTarget?: (context: ApiContext, path: string) => boolean
  chooseRecovery?: (
    context: ApiContext,
    filePath: string,
    recoveryPath: string,
    onDisk: boolean,
  ) => Promise<'restore' | 'discard' | 'dismissed'>
  renderPdf?: (context: ApiContext, request: WorkbookPdfRequest) => Promise<Uint8Array>
  choosePdfExportPath?: (context: ApiContext, fileName: string) => Promise<string | null>
  canExportPdfPath?: (context: ApiContext, path: string) => boolean
}

interface WorkbookSession {
  id: string
  path: string
  snapshotPath: string
  sha256: string
  file: Record<string, unknown>
  sheetNames: Map<string, string>
  password?: string
  suggestSaveAs?: string
  csvImport?: boolean
  csvSourcePath?: string
  csvSourceSha?: string
  importTempDir?: string
  restoreTarget?: string
  restoreTargetSha?: string
  emptySource?: boolean
  emptyCsv?: boolean
  unsavedNew?: boolean
  automaticRecoveryDisabled?: boolean
}

interface RendererState {
  context:ApiContext
  emit: ApiContext['emit']
  key:string
  launchUrl: string
  queuedPath: string | null
  newBlank: boolean
  queuedBlank:boolean
  pendingEncryptedPath: string | null
  importController: AbortController | null
  sessions: Map<string, WorkbookSession>
  pdfExports: Map<string | null, { id: string; path: string; count: number; parts: Uint8Array[] }>
  saveTransfers: WorkbookSaveTransferStore
  csvExportGrants: Set<string>
}

function asRecord(value: unknown): Record<string, unknown> | null {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) return null
  return value as Record<string, unknown>
}

function automaticRecoveryDisabled(sheets: unknown[]): boolean {
  const maxWorksheetXmlBytes = 64 * 1024 * 1024
  return sheets.some((entry) => {
    const sheet = asRecord(entry)
    return typeof sheet?.sourceXmlBytes === 'number' && sheet.sourceXmlBytes > maxWorksheetXmlBytes
  })
}

function hashFile(path: string): Promise<string> {
  return new Promise((resolveHash, reject) => {
    const hash = createHash('sha256')
    const stream = createReadStream(path)
    stream.on('data', (chunk) => hash.update(chunk))
    stream.once('error', reject)
    stream.once('end', () => resolveHash(hash.digest('hex')))
  })
}

async function cfbFile(path: string): Promise<boolean> {
  const handle = await open(path, 'r')
  try {
    const header = Buffer.alloc(8)
    const { bytesRead } = await handle.read(header, 0, header.length, 0)
    return isCfbFile(header.subarray(0, bytesRead))
  } finally {
    await handle.close()
  }
}

function parseLaunchUrl(ctx: ApiContext): URL {
  const value = ctx.meta?.url
  try {
    return new URL(typeof value === 'string' ? value : '/', 'http://localhost')
  } catch {
    return new URL('/', 'http://localhost')
  }
}

function getSession(state: RendererState, raw: unknown): WorkbookSession {
  const input = asRecord(raw)
  const sessionId = input?.sessionId
  if (typeof sessionId !== 'string') throw new Error('A workbook session id is required.')
  const session = state.sessions.get(sessionId)
  if (!session) throw new Error('Unknown workbook session.')
  return session
}

function validateRangeRequest(value: unknown, session: WorkbookSession): Record<string, unknown> {
  const input = asRecord(value)
  const range = asRecord(input?.range)
  if (
    typeof input?.sessionId !== 'string' ||
    input.sessionId !== session.id ||
    typeof input.sheetId !== 'string' ||
    !range ||
    !['startRow', 'endRow', 'startColumn', 'endColumn'].every((key) =>
      Number.isSafeInteger(range[key]),
    )
  ) {
    throw new Error('Invalid workbook range request.')
  }
  const startRow = range.startRow as number
  const endRow = range.endRow as number
  const startColumn = range.startColumn as number
  const endColumn = range.endColumn as number
  if (startRow > endRow || startColumn > endColumn) {
    throw new Error('Workbook range boundaries are reversed.')
  }
  if ((endRow - startRow + 1) * (endColumn - startColumn + 1) > 262_144) {
    throw new Error('Workbook range exceeds the read limit.')
  }
  return input
}

function mapSheetState(
  value: unknown,
  resolveName: (sheetId: string) => string,
  nested?: string,
): Record<string, unknown>[] {
  if (!Array.isArray(value)) return []
  return value.map((raw) => {
    const item = asRecord(raw)
    if (!item || typeof item.sheetId !== 'string') throw new Error('Invalid workbook sheet state.')
    const { sheetId, ...rest } = item
    return {
      ...rest,
      sheetName: resolveName(sheetId),
      ...(nested && item[nested] !== undefined ? { [nested]: item[nested] } : {}),
    }
  })
}

function mapHyperlinkEdits(
  value: unknown,
  resolveName: (sheetId: string) => string,
): Record<string, unknown>[] {
  const grouped = new Map<string, Record<string, unknown>[]>()
  if (!Array.isArray(value)) return []
  for (const raw of value) {
    const item = asRecord(raw)
    if (!item || typeof item.sheetId !== 'string')
      throw new Error('Invalid workbook hyperlink edit.')
    const sheetName = resolveName(item.sheetId)
    const edits = grouped.get(sheetName) ?? []
    edits.push({ row: item.row, column: item.column, target: item.target })
    grouped.set(sheetName, edits)
  }
  return [...grouped].map(([sheetName, edits]) => ({ sheetName, edits }))
}

function mapPivotAdditions(
  value: unknown,
  resolveName: (sheetId: string) => string,
): Record<string, unknown>[] {
  if (!Array.isArray(value)) return []
  return value.map((raw) => {
    const item = asRecord(raw)
    if (!item || typeof item.sheetId !== 'string' || typeof item.sourceSheetId !== 'string') {
      throw new Error('Invalid workbook pivot addition.')
    }
    const { sheetId, sourceSheetId, ...rest } = item
    return {
      ...rest,
      sheetName: resolveName(sheetId),
      sourceSheetName: resolveName(sourceSheetId),
    }
  })
}

function mapSlicerState(
  value: unknown,
  resolveName: (sheetId: string) => string,
): Record<string, unknown> | null {
  if (value === null || value === undefined) return null
  const state = asRecord(value)
  if (!state || !Array.isArray(state.slicers) || !Array.isArray(state.removals)) {
    throw new Error('Invalid workbook slicer state.')
  }
  return {
    removals: state.removals,
    slicers: state.slicers.map((raw) => {
      const slicer = asRecord(raw)
      if (!slicer || typeof slicer.sheetId !== 'string') {
        throw new Error('Invalid workbook slicer.')
      }
      const { sheetId, ...rest } = slicer
      return { ...rest, sheetName: resolveName(sheetId) }
    }),
  }
}

function mapFormulaValues(
  value: unknown,
  resolveName: (sheetId: string) => string,
): Record<string, unknown>[] {
  const grouped = new Map<string, Record<string, unknown>[]>()
  if (!Array.isArray(value)) return []
  for (const raw of value) {
    const item = asRecord(raw)
    if (!item || typeof item.sheetId !== 'string') {
      throw new Error('Invalid workbook calculated value.')
    }
    const sheetName = resolveName(item.sheetId)
    const cells = grouped.get(sheetName) ?? []
    cells.push({ row: item.row, column: item.column, value: item.value })
    grouped.set(sheetName, cells)
  }
  return [...grouped].map(([sheetName, cells]) => ({ sheetName, cells }))
}

function mapPivotRefreshUpdates(
  value: unknown,
  resolveName: (sheetId: string) => string,
): Record<string, unknown>[] {
  if (!Array.isArray(value)) return []
  return value.map((raw) => {
    const update = asRecord(raw)
    if (!update || typeof update.sheetId !== 'string') {
      throw new Error('Invalid workbook pivot refresh update.')
    }
    const { sheetId, relayout: rawRelayout, ...rest } = update
    let relayout: Record<string, unknown> | undefined
    if (rawRelayout !== undefined) {
      const source = asRecord(rawRelayout)
      if (!source || typeof source.sourceSheetId !== 'string') {
        throw new Error('Invalid workbook pivot layout.')
      }
      const { sourceSheetId, sheetId: _newSheetId, ...layout } = source
      relayout = { ...layout, sourceSheetName: resolveName(sourceSheetId) }
    }
    return {
      ...rest,
      sheetName: resolveName(sheetId),
      ...(relayout ? { relayout } : {}),
    }
  })
}

function mapTableAdditions(
  value: unknown,
  resolveName: (sheetId: string) => string,
): Record<string, unknown>[] {
  if (!Array.isArray(value)) return []
  return value.map((raw) => {
    const table = asRecord(raw)
    if (!table || typeof table.sheetId !== 'string') throw new Error('Invalid workbook table.')
    return {
      sheetName: resolveName(table.sheetId),
      area: table.area,
      name: table.name,
      columnNames: table.columnNames,
      style: table.style,
      bandedRows: table.bandedRows,
      options: {
        headerRow: table.headerRow,
        totalsRow: table.totalsRow,
        firstColumn: table.firstColumn,
        lastColumn: table.lastColumn,
        bandedColumns: table.bandedColumns,
        filterButton: table.filterButton,
      },
    }
  })
}

function legacyCsvCharset(language: string): string | undefined {
  const value = language.toLowerCase()
  if (value === 'zh-tw' || value === 'zh-hant') return 'big5'
  if (value.startsWith('zh')) return 'gb18030'
  if (value.startsWith('ja')) return 'shift_jis'
  if (value.startsWith('ko')) return 'euc-kr'
  return undefined
}

function sanitizeAutoRenameBase(raw: string): string | null {
  const cleaned = raw
    // eslint-disable-next-line no-control-regex -- strip filename control characters
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^\.+|\.+$/g, '')
    .trim()
  if (!cleaned) return null
  return cleaned.length > 40 ? cleaned.slice(0, 40).trim() : cleaned
}

async function defaultRecoveryChoice(
  context: ApiContext,
  filePath: string,
  onDisk: boolean,
): Promise<'restore' | 'discard' | 'dismissed'> {
  if (!context.dialog) return 'dismissed'
  try {
    const result = await context.dialog.showMessageBox({
      type: 'question',
      title: 'Recovered version found',
      message: `Unsaved changes are available for ${basename(filePath)}.`,
      detail: onDisk
        ? 'Restore the autosaved version? Saving after a restore overwrites the original file.'
        : 'Restore the autosaved version of this new workbook?',
      buttons: ['Restore', 'Discard'],
      defaultId: 0,
      cancelId: 1,
    })
    return result.response === 0 ? 'restore' : 'discard'
  } catch {
    return 'dismissed'
  }
}

async function confirmLegacyWorkbookImport(
  context: ApiContext,
  extension: string,
): Promise<boolean> {
  if (!context.dialog) return true
  const result = await context.dialog.showMessageBox({
    type: 'question',
    title: 'Convert workbook',
    message: `Convert this ${extension.toUpperCase()} workbook to XLSX?`,
    detail: 'Some formatting and workbook features may not be preserved.',
    buttons: ['Cancel', 'Continue'],
    defaultId: 1,
    cancelId: 0,
  })
  return result.response === 1
}

function sniffImageType(bytes: Uint8Array): 'image/png' | 'image/jpeg' | 'image/gif' | null {
  if (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    return 'image/png'
  }
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return 'image/jpeg'
  }
  if (bytes.length >= 6 && Buffer.from(bytes.subarray(0, 4)).toString('latin1') === 'GIF8') {
    return 'image/gif'
  }
  return null
}

export function registerSheetsRuntimeService(
  core: BackendCore,
  options: SheetsRuntimeServiceOptions,
): {
  close(): Promise<void>
  resolvePath(context: ApiContext, sessionId: string): string | null
  workbookPaths(context:ApiContext): string[]
  drafts: ReturnType<typeof createWorkbookDrafts>
  unsavedNewPaths(context:ApiContext):string[]
  renameWorkbook(context:ApiContext,oldPath:string,newPath:string):Promise<boolean>
} {
  const client = new XlsxSidecarClient(options.sidecarPath)
  core.register('shell:open-external', async (raw, context) => {
    const url = safeExternalUrl(raw)
    if (!url) throw new Error('Only http(s) links can be opened.')
    await context.openExternal?.(url)
  })
  const picker = registerWorkbookPicker(core,options.activateTab)
  const renderers = new Map<string, RendererState>()
  client.onProcessExit(()=>{
    for(const state of renderers.values())if(state.sessions.size)state.emit?.('workbook:sidecar-crashed',undefined)
  })
  const sessionsFor=(ctx:ApiContext)=>[...(renderers.get(rendererStateKey(ctx)??'')?.sessions.values()??[])]
  const suggestedPathTaken=(path:string)=>{
    for(const state of renderers.values())for(const session of state.sessions.values())if(session.suggestSaveAs===path)return true
    return false
  }
  const drafts=createWorkbookDrafts(options.userDataDir,suggestedPathTaken)
  const snapshotDir = join(options.userDataDir, 'sheets-sessions')

  core.register('workbook:create-document', async (raw, context) => {
    const request = asRecord(raw)
    const type = request?.type
    const title = typeof request?.title === 'string' ? request.title : ''
    const content = typeof request?.content === 'string' ? request.content : ''
    const sheetName = typeof request?.sheetName === 'string' ? request.sheetName : 'Sheet1'
    if(type!=='csv' && type!=='xlsx') {
      const document=parseSlidesCreateDocumentRequest(raw)
      if(document)return runDocumentCreator(options.createDocument,document,context)
      return {ok:false,error:'Invalid workbook create-document request.'}
    }
    if (title.length>200 || !title.trim() || !content.trim()) {
      return { ok: false, error: 'Invalid workbook create-document request.' }
    }
    if (!options.defaultSaveDir)
      return { ok: false, error: 'Workbook creation is unavailable in this host.' }
    if (content.length > 64_000_000)
      return { ok: false, error: 'Workbook content exceeds the 64 million character limit.' }
    const base = sanitizeGeneratedDocumentName(title)
    const directory = options.defaultSaveDir()
    await mkdir(directory, { recursive: true })
    const extension = type === 'csv' ? '.csv' : '.xlsx'
    let path = join(directory, base + extension)
    for (
      let suffix = 2;
      await stat(path).then(
        () => true,
        () => false,
      );
      suffix++
    ) {
      path = join(directory, base + '-' + suffix + extension)
    }
    try {
      const bytes =
        type === 'csv'
          ? Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(content, 'utf8')])
          : (await csvToXlsxBufferForOpen(content, sheetName)).buffer
      await atomicWriteFile(path, bytes)
      await options.onGeneratedFile?.(context, path)
      return { ok: true, path }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })
  core.register('workbook:csv-save-confirm', async (_raw, context) => {
    if (!context.dialog || context.signal?.aborted) return 'cancel'
    const labels = options.csvSaveConfirmLabels?.() ?? {
      message: 'Keep this workbook in CSV format?',
      detail: 'CSV keeps cell values but does not preserve workbook formatting or features.',
      continue: 'Continue with CSV',
      keepXlsx: 'Keep XLSX',
      cancel: 'Cancel',
    }
    const { response } = await context.dialog.showMessageBox({
      type: 'warning',
      message: labels.message,
      detail: labels.detail,
      buttons: [labels.continue, labels.keepXlsx, labels.cancel],
      defaultId: 0,
      cancelId: 2,
    })
    return response === 0 ? 'csv' : response === 1 ? 'xlsx' : 'cancel'
  })

  const notifyFileOpened = async (ctx: ApiContext, path: string): Promise<string> => {
    const moved = await options.onFileOpened?.(ctx, path)
    return typeof moved === 'string' && moved ? resolve(moved) : path
  }

  const closeSession = async (
    state: RendererState,
    sessionId: string,
    preserveImportTempDir = false,
    discardUnsavedNewRecovery = false,
  ): Promise<void> => {
    const session = state.sessions.get(sessionId)
    if (!session) return
    picker.remove(state.key,sessionId)
    state.saveTransfers.discardSession(sessionId)
    state.pdfExports.delete(sessionId)
    state.sessions.delete(sessionId)
    if (discardUnsavedNewRecovery && session.unsavedNew && session.suggestSaveAs) {
      await drafts.forget(session.suggestSaveAs).catch(() => {})
    }
    await client.close(sessionId).catch(() => {})
    await rm(session.snapshotPath, { force: true }).catch(() => {})
    if (session.importTempDir && !preserveImportTempDir) {
      drafts.forgetName(session.path)
      await rm(session.importTempDir, { recursive: true, force: true }).catch(() => {})
    }
  }

  const closeRenderer = async (key: string): Promise<void> => {
    const state = renderers.get(key)
    if (!state) return
    state.importController?.abort()
    state.importController = null
    picker.remove(key)
    renderers.delete(key)
    state.pdfExports.clear()
    state.saveTransfers.dispose()
    await Promise.all([...state.sessions.keys()].map((sessionId) => closeSession(state, sessionId)))
  }

  const rendererState = (ctx: ApiContext): RendererState => {
    const key = rendererStateKey(ctx)
    if (key === null) throw new Error('A renderer id is required.')
    const existing = renderers.get(key)
    if (existing) return existing
    const url = parseLaunchUrl(ctx)
    const created: RendererState = {
      context:ctx,
      key,
      emit:ctx.emit,
      launchUrl: url.toString(),
      queuedPath:
        ctx.transport !== 'electron' &&
        (url.hostname === 'sheets' || url.pathname.startsWith('/sheets/'))
          ? url.searchParams.get('path')
          : null,
      queuedBlank:ctx.transport!=='electron' && (url.hostname==='sheets'||url.pathname.startsWith('/sheets/')) && url.searchParams.get('new')==='1' && !url.searchParams.get('path'),
      newBlank:
        (url.hostname === 'sheets' || url.pathname.startsWith('/sheets/')) &&
        url.searchParams.get('new') === '1',
      pendingEncryptedPath: null,
      importController: null,
      sessions: new Map(),
      pdfExports: new Map(),
      saveTransfers: new WorkbookSaveTransferStore(),
      csvExportGrants: new Set(),
    }
    renderers.set(key, created)
    ctx.signal?.addEventListener('abort', () => void closeRenderer(key), { once: true })
    return created
  }

  core.register('sheets:ai-generate-image', (params, context) => {
    const input = asRecord(params) ?? {}
    const sessions = [...rendererState(context).sessions.values()]
    const roots = new Set<string>(documentMediaRoots(null, join(tmpdir(), 'genoffice-pasted')))
    for (const session of sessions) {
      for (const root of documentMediaRoots(session.path, null)) roots.add(root)
    }
    return generateImageTool(
      join(options.userDataDir, 'ai-settings.json'),
      {
        prompt: String(input.prompt ?? ''),
        ...(input.aspectRatio ? {aspectRatio:String(input.aspectRatio)} : {}),
      },
      { mediaRoots: [...roots] },
    )
  })

  const openWorkbook = async (
    rawPath: string,
    state: RendererState,
    ctx: ApiContext,
    password?: string,
    openOptions?: {
      notify?: boolean
      recent?: boolean
      readOnly?: boolean
      skipRecoveryPrompt?: boolean
    },
  ): Promise<unknown> => {
    const path = resolve(rawPath)
    const extension = extname(path).toLowerCase()
    const info = await stat(path).catch(() => null)
    if (!info?.isFile()) return null

    const unsavedNew =
      openOptions?.readOnly === true ? null : drafts.lookup(path)
    const importExtensions = new Set(['.csv', '.tsv', '.xls', '.ods', '.ots'])
    let openPath = path
    let importTempDir = unsavedNew?.tempDir
    let csvImport = false
    let csvSourcePath: string | undefined
    let csvSourceSha: string | undefined
    let emptyCsv = false
    let suggestSaveAs = unsavedNew?.suggestSaveAs
    let restoreTarget: string | undefined
    let restoreTargetSha: string | undefined
    let emptySource = false
    let snapshotBytes: Buffer | null = null
    let passwordProtected = false
    let sessionCreated = false
    const importController = new AbortController()
    state.importController?.abort()
    state.importController = importController
    const assertOpenIsCurrent = (): void => {
      importController.signal.throwIfAborted()
      ctx.signal?.throwIfAborted()
      const key = rendererStateKey(ctx)
      if (
        key === null ||
        renderers.get(key) !== state ||
        state.importController !== importController
      ) {
        throw new Error('Workbook open was superseded.')
      }
    }
    const reportImport = (progress: { phase: 'read' | 'write'; fraction: number }): void => {
      if(state.importController===importController&&!importController.signal.aborted&&!ctx.signal?.aborted)ctx.emit?.('workbook:import-progress', progress)
    }
    try {
      if (
        unsavedNew === null &&
        openOptions?.skipRecoveryPrompt !== true &&
        (extension === '.ods' || extension === '.ots')
      ) {
        if (!(await confirmLegacyWorkbookImport(ctx, extension))) return null
      }

      if (unsavedNew === null && (extension === '.xlsx' || extension === '.xlsm')) {
        if (await cfbFile(path)) {
          const original = await readFile(path)
          if (!isEncryptedOoxml(original)) throw new Error('Unsupported compound workbook format.')
          passwordProtected = true
          if (password === undefined) {
            if (openOptions?.readOnly !== true) state.pendingEncryptedPath = path
            return { passwordRequired: true, path }
          }
          snapshotBytes = await decryptOoxml(original, password)
        }
      }

      const recoveryKey = unsavedNew?.suggestSaveAs ?? path
      const canOfferRecovery =
        !passwordProtected &&
        openOptions?.skipRecoveryPrompt !== true &&
        openOptions?.readOnly !== true &&
        !['.csv', '.tsv', '.xls', '.ods', '.ots'].includes(extension)
      if (canOfferRecovery) {
        const recoveryPath = recoveryPathFor(options.userDataDir, recoveryKey)
        const recoveryExists = await stat(recoveryPath)
          .then((entry) => entry.isFile())
          .catch(() => false)
        const recoveryIndexed =
          unsavedNew === null ||
          (await readRecoveryIndex(options.userDataDir)).includes(recoveryKey)
        if (recoveryExists && recoveryIndexed) {
          const choice =
            ctx.transport === 'electron' && options.chooseRecovery
              ? await options.chooseRecovery(ctx, recoveryKey, recoveryPath, unsavedNew === null)
              : await defaultRecoveryChoice(ctx, recoveryKey, unsavedNew === null)
          assertOpenIsCurrent()
          if (choice === 'restore') {
            if (unsavedNew) {
              await copyFile(recoveryPath, path)
              openPath = path
            } else {
              openPath = recoveryPath
              snapshotBytes = null
              restoreTarget = path
              restoreTargetSha = await hashFile(path).catch(() => undefined)
            }
          } else if (choice === 'discard') {
            if (unsavedNew) await drafts.forget(recoveryKey)
            else await forgetRecovery(options.userDataDir, recoveryKey)
          }
        }
      }

      if (
        unsavedNew === null &&
        (importExtensions.has(extension) ||
          (extension === '.xlsx' && info.size === 0 && openPath === path))
      ) {
        await mkdir(options.userDataDir, { recursive: true })
        importTempDir = await mkdtemp(join(options.userDataDir, 'sheets-import-'))
        openPath = join(importTempDir, `${basename(path).replace(/\.[^.]+$/, '')}.xlsx`)
        if (extension === '.csv' || extension === '.tsv') {
          const limit = 512 * 1024 * 1024
          if (info.size > limit) throw new Error('The delimited import exceeds the 512 MB limit.')
          const bytes = await readFile(path)
          const text = decodeCsvBuffer(bytes, legacyCsvCharset(options.language()))
          const converted = await csvToXlsxBufferForOpen(
            text,
            'Sheet1',
            extension === '.tsv' ? '\t' : undefined,
            {
              signal: importController.signal,
              onProgress: (progress) => {
                reportImport(progress)
              },
            },
          )
          emptyCsv = converted.empty
          await writeFile(openPath, converted.buffer)
          csvImport = true
          csvSourcePath = path
          csvSourceSha = await hashFile(path).catch(() => undefined)
        } else if (extension === '.xlsx' && info.size === 0) {
          const converted = await csvToXlsxBufferForOpen('', 'Sheet1')
          await writeFile(openPath, converted.buffer)
          emptySource = true
          restoreTarget = path
          restoreTargetSha = await hashFile(path).catch(() => undefined)
        } else {
          if (info.size > 512 * 1024 * 1024) {
            throw new Error('The legacy workbook exceeds the 512 MB import limit.')
          }
          await client.convertWorkbook({ path, targetPath: openPath })
          suggestSaveAs = path.replace(/\.[^.]+$/, '.xlsx')
        }
      }
      assertOpenIsCurrent()
      if (!snapshotBytes && (await cfbFile(openPath))) {
        const original = await readFile(openPath)
        if (!isEncryptedOoxml(original)) throw new Error('Unsupported compound workbook format.')
        passwordProtected = true
        if (password === undefined) {
          state.pendingEncryptedPath = path
          if (importTempDir)
            await rm(importTempDir, { recursive: true, force: true }).catch(() => {})
          return { passwordRequired: true, path }
        }
        snapshotBytes = await decryptOoxml(original, password)
      }

      await mkdir(snapshotDir, { recursive: true })
      const snapshotPath = join(snapshotDir, randomUUID() + extname(openPath).toLowerCase())
      if (snapshotBytes) await writeFile(snapshotPath, snapshotBytes)
      else await copyFile(openPath, snapshotPath)

      try {
        const opened = asRecord(
          await client.open(snapshotPath, options.language(), undefined, true),
        )
        const sessionId = opened?.sessionId
        const sheets = Array.isArray(opened?.sheets) ? opened.sheets : []
        if (typeof sessionId !== 'string' || !sheets.length) {
          throw new Error('The XLSX sidecar returned an invalid workbook session.')
        }
        const recoveryDisabled = automaticRecoveryDisabled(sheets)
        try {
          assertOpenIsCurrent()
        } catch (error) {
          await client.close(sessionId).catch(() => {})
          throw error
        }
        const digest = await hashFile(path)
        const file = {
          ...opened,
          name: basename(path),
          path,
          sha256: digest,
          fileBytes: info.size,
          readOnly: openOptions?.readOnly === true,
          needsSaveAs: suggestSaveAs !== undefined,
          ...(unsavedNew === null ? {} : { unsavedNew: true }),
          passwordProtected,
          ...(csvSourcePath === undefined ? {} : { csvPath: csvSourcePath }),
          ...(emptyCsv ? { emptyCsv: true } : {}),
          restoredFromRecovery: restoreTarget !== undefined,
          automaticRecoveryDisabled: recoveryDisabled,
        }
        const sheetNames = new Map<string, string>()
        for (const entry of sheets) {
          const sheet = asRecord(entry)
          if (typeof sheet?.id === 'string' && typeof sheet.name === 'string') {
            sheetNames.set(sheet.id, sheet.name)
          }
        }
        state.pendingEncryptedPath = null
        state.sessions.set(sessionId, {
          id: sessionId,
          path,
          snapshotPath,
          sha256: digest,
          file,
          sheetNames,
          ...(password === undefined ? {} : { password }),
          ...(suggestSaveAs === undefined ? {} : { suggestSaveAs }),
          ...(csvImport ? { csvImport } : {}),
          ...(csvSourcePath === undefined ? {} : { csvSourcePath }),
          ...(csvSourceSha === undefined ? {} : { csvSourceSha }),
          ...(importTempDir === undefined ? {} : { importTempDir }),
          ...(restoreTarget === undefined ? {} : { restoreTarget }),
          ...(restoreTargetSha === undefined ? {} : { restoreTargetSha }),
          ...(emptySource ? { emptySource } : {}),
          ...(unsavedNew === null ? {} : { unsavedNew: true }),
          automaticRecoveryDisabled: recoveryDisabled,
          ...(emptyCsv ? { emptyCsv } : {}),
        })
        sessionCreated = true
        if (unsavedNew) drafts.opened(path)
        const shouldNotify = !ctx.headlessExport && openOptions?.notify !== false && unsavedNew === null
        const finalPath = shouldNotify ? await notifyFileOpened(ctx, path) : path
        if (finalPath !== path) {
          const current = state.sessions.get(sessionId)
          if (current) {
            current.path = finalPath
            if (current.restoreTarget === path) current.restoreTarget = finalPath
            current.file = { ...file, path: finalPath, name: basename(finalPath) }
          }
        }
        if (shouldNotify) picker.show(ctx,sessionId,finalPath)
        if (openOptions?.recent !== false && shouldNotify) {
          options.library.recordRecentFile(finalPath)
        }
        return finalPath === path ? file : { ...file, path: finalPath, name: basename(finalPath) }
      } catch (error) {
        await rm(snapshotPath, { force: true }).catch(() => {})
        throw error
      }
    } catch (error) {
      if (importTempDir && !sessionCreated) {
        if(unsavedNew){drafts.opened(path);drafts.forgetName(path)}
        await rm(importTempDir, { recursive: true, force: true }).catch(() => {})
      }
      if(state.importController===importController&&importController.signal.aborted)return null
      throw error
    } finally {
      if (state.importController === importController){
        state.importController = null
        if(!ctx.signal?.aborted&&(extension==='.csv'||extension==='.tsv'))ctx.emit?.('workbook:import-progress',null)
      }
    }
  }

  const openMergeWorkbooks = async (
    paths: string[],
    state: RendererState,
    ctx: ApiContext,
  ): Promise<unknown[] | null> => {
    const files: unknown[] = []
    const openedSessionIds: string[] = []
    try {
      for (const path of paths.slice(0, 20)) {
        const file = await openWorkbook(path, state, ctx, undefined, {
          notify: false,
          recent: false,
          readOnly: true,
          skipRecoveryPrompt: true,
        })
        const opened = asRecord(file)
        if (opened && opened.passwordRequired !== true) {
          files.push(file)
          if (typeof opened.sessionId === 'string') openedSessionIds.push(opened.sessionId)
        }
      }
      return files.length > 0 ? files : null
    } catch (error) {
      await Promise.all(openedSessionIds.map((sessionId) => closeSession(state, sessionId)))
      throw error
    }
  }

  core.register('sheets:consume-new-blank', (_params, ctx) => {
    const state = rendererState(ctx)
    const queuedNewBlank =
      ctx.transport === 'electron' ? options.consumeNewBlank?.() === true : false
    const value = state.newBlank || queuedNewBlank
    state.newBlank = false
    return value
  })
  core.register('sheets:has-queued-workbook', (_params, ctx) => {
    const state = rendererState(ctx)
    return (
      state.queuedBlank || state.queuedPath !== null ||
      (ctx.transport === 'electron' && typeof ctx.senderId === 'number'
        ? options.hasQueuedWorkbook?.(ctx.senderId) === true
        : false)
    )
  })
  core.register('sheets:consume-headless-export', (_params, ctx) =>
    ctx.headlessExport?.editor === 'sheets'
      ? ctx.headlessExport.takeOutputPath()
      : ctx.transport === 'electron' && typeof ctx.senderId === 'number'
        ? (options.consumeHeadlessExport?.(ctx.senderId) ?? null)
        : null,
  )
  core.register('sheets:is-headless-export', (_params, ctx) =>
    ctx.headlessExport?.editor === 'sheets' ||
    (ctx.transport === 'electron' && typeof ctx.senderId === 'number' && options.isHeadlessExport?.(ctx.senderId) === true),
  )
  core.register('workbook:cancel-import', (_params, ctx) => {
    rendererState(ctx).importController?.abort()
  })

  core.register('workbook:select', async (_params, ctx) => {
    const state = rendererState(ctx)
    let path = state.queuedPath
    state.queuedPath = null
    if (!path && state.queuedBlank) {
      state.queuedBlank=false
      const draft = await drafts.create(core.paths.newFileFolder(ctx) ?? options.defaultSaveDir?.() ?? homedir(), 'Untitled')
      if(ctx.signal?.aborted || renderers.get(state.key)!==state){await drafts.discard(draft.path);return null}
      path=draft.path
    }
    if (!path && ctx.transport === 'electron' && typeof ctx.senderId === 'number') {
      path = options.consumeQueuedWorkbook?.(ctx.senderId) ?? null
    }
    if (!path) {
      const selection = await ctx.dialog?.showOpenDialog({
        title: 'Open workbook',
        filters: [
          {
            name: 'Excel workbooks',
            extensions: ['xlsx', 'xlsm', 'xls', 'ods', 'ots', 'csv', 'tsv'],
          },
        ],
      })
      if (!selection || selection.canceled || !selection.filePaths[0]) return null
      path = selection.filePaths[0]!
    }
    return openWorkbook(path, state, ctx)
  })
  core.register('workbook:select-for-merge', async (_params, ctx) => {
    const selection = await ctx.dialog?.showOpenDialog({
      title: 'Select workbooks',
      properties: ['openFile', 'multiSelections'],
      filters: [
        {
          name: 'Excel workbooks',
          extensions: ['xlsx', 'xlsm', 'xls', 'ods', 'ots', 'csv', 'tsv'],
        },
      ],
    })
    if (!selection || selection.canceled || selection.filePaths.length === 0) return null
    const state = rendererState(ctx)
    return openMergeWorkbooks(selection.filePaths, state, ctx)
  })
  core.register('workbook:open-for-merge', async (params, ctx) => {
    if (!Array.isArray(params) || params.length === 0 || params.length > 20) {
      throw new Error('Invalid merge paths.')
    }
    const state = rendererState(ctx)
    const paths: string[] = []
    for (const rawPath of params) {
      if (typeof rawPath !== 'string' || rawPath.length === 0)
        throw new Error('Invalid merge path.')
      const path = resolve(rawPath)
      if (ctx.transport === 'electron' && options.canReadMergeSource?.(ctx, path) !== true) {
        throw new Error('Merge source is not attached to this view.')
      }
      const extension = extname(path).slice(1).toLowerCase()
      if (!['xlsx', 'xlsm', 'xls', 'ods', 'ots', 'csv', 'tsv'].includes(extension)) {
        throw new Error(`Unsupported merge source: ${extension}`)
      }
      const info = await stat(path).catch(() => null)
      if (!info?.isFile()) throw new Error('Merge source not found.')
      paths.push(path)
    }
    return openMergeWorkbooks(paths, state, ctx)
  })

  core.register('workbook:open-encrypted', async (params, ctx) => {
    const input = asRecord(params)
    const state = rendererState(ctx)
    if (
      typeof input?.path !== 'string' ||
      typeof input.password !== 'string' ||
      input.password.length === 0 ||
      resolve(input.path) !== state.pendingEncryptedPath
    ) {
      throw new Error('Invalid encrypted workbook request.')
    }
    return openWorkbook(input.path, state, ctx, input.password)
  })

  core.register('workbook:update-password', async (params, ctx) => {
    const input = asRecord(params)
    if (
      typeof input?.sessionId !== 'string' ||
      typeof input.newPassword !== 'string' ||
      input.newPassword.length === 0 ||
      input.newPassword.length > 1024
    ) {
      throw new Error('Invalid workbook password update request.')
    }
    const state = rendererState(ctx)
    const session = getSession(state, { sessionId: input.sessionId })
    if (session.password === undefined) throw new Error('This workbook is not password protected.')
    const currentHash = await hashFile(session.path).catch(() => null)
    if (currentHash !== null && currentHash !== session.sha256) {
      throw new Error('The workbook changed outside GenOffice.')
    }
    const encrypted = Buffer.from(
      await encryptOoxml(await readFile(session.snapshotPath), input.newPassword),
    )
    await atomicWriteFile(session.path, encrypted)
    session.sha256 = createHash('sha256').update(encrypted).digest('hex')
    session.password = input.newPassword
    session.file = {
      ...session.file,
      sha256: session.sha256,
      fileBytes: encrypted.byteLength,
      passwordProtected: true,
    }
    return {
      sha256: session.sha256,
      fileBytes: encrypted.byteLength,
      passwordProtected: true as const,
    }
  })

  core.register('workbook:reopen', async (params, ctx) => {
    if (typeof params !== 'string') return null
    const state = rendererState(ctx)
    const path = resolve(params)
    const isOwnedPath = [...state.sessions.values()].some(
      (session) => resolve(session.path) === path,
    )
    if (!isOwnedPath) throw new Error('Workbook is not open in this view.')
    return openWorkbook(path, state, ctx)
  })

  core.register('workbook:read-range', async (params, ctx) => {
    const state = rendererState(ctx)
    const session = getSession(state, params)
    return client.readRange(validateRangeRequest(params, session))
  })
  core.register('workbook:read-formulas', async (params, ctx) => {
    const state = rendererState(ctx)
    const session = getSession(state, params)
    const input = asRecord(params)
    if (typeof input?.sheetId !== 'string' || input.sessionId !== session.id) {
      throw new Error('Invalid workbook formula request.')
    }
    return client.readFormulaCells(input)
  })
  core.register('workbook:filter-rows', async (params, ctx) => {
    const state = rendererState(ctx)
    const session = getSession(state, params)
    const input = asRecord(params)
    if (typeof input?.sheetId !== 'string' || input.sessionId !== session.id) {
      throw new Error('Invalid workbook filter request.')
    }
    return client.filterRows(input)
  })
  core.register('workbook:find-cells', async (params, ctx) => {
    const state = rendererState(ctx)
    const session = getSession(state, params)
    const input = asRecord(params)
    if (input?.sessionId !== session.id) throw new Error('Invalid workbook find request.')
    return client.findCells({ ...input, sessionId: session.id })
  })
  core.register('workbook:read-row-outline', async (params, ctx) => {
    const state = rendererState(ctx)
    const session = getSession(state, params)
    const input = asRecord(params)
    if (typeof input?.sheetId !== 'string' || input.sessionId !== session.id) {
      throw new Error('Invalid workbook outline request.')
    }
    return client.readRowOutline(input)
  })
  core.register('workbook:read-media', async (params, ctx) => {
    const state = rendererState(ctx)
    const session = getSession(state, params)
    const input = asRecord(params)
    if (typeof input?.visualId !== 'string' || input.sessionId !== session.id) {
      throw new Error('Invalid workbook media request.')
    }
    return client.readMedia({ sessionId: session.id, visualId: input.visualId })
  })
  core.register('workbook:select-external-link-source', async (_params, ctx) => {
    const selection = await ctx.dialog?.showOpenDialog({
      title: 'Select workbook',
      filters: [{ name: 'Excel workbooks', extensions: ['xlsx', 'xlsm', 'xls', 'ods', 'ots'] }],
    })
    return selection && !selection.canceled ? (selection.filePaths[0] ?? null) : null
  })
  core.register('shell:reveal-link-source', async (raw,context)=>{
    const input=asRecord(raw)
    if (!options.revealSource || typeof input?.index!=='number' || !Number.isInteger(input.index) || input.index<1)return
    const state=rendererState(context)
    const session=getSession(state,raw)
    const listing=await client.listExternalLinks({path:session.path})
    const source=listing.links.find(link=>link.index===input.index)?.source
    if(!source || !(await stat(source).catch(()=>null))?.isFile() || context.signal?.aborted || state.sessions.get(session.id)!==session)return
    options.revealSource(context,source)
  })
  core.register('workbook:auto-rename', async (params, ctx) => {
    if (!Array.isArray(params) || params.length !== 2 || typeof params[0] !== 'string') {
      throw new Error('Invalid workbook auto-rename request.')
    }
    const [sessionId, rawBaseName] = params
    const state = rendererState(ctx)
    const session = getSession(state, { sessionId })
    if(!drafts.isUntitled(session.path))return {renamed:false}
    if (typeof rawBaseName !== 'string' || rawBaseName.length < 1 || rawBaseName.length > 100) {
      throw new Error('Invalid workbook auto-rename name.')
    }
    const baseName = sanitizeAutoRenameBase(rawBaseName)
    if (!baseName) return { renamed: false }

    if (session.suggestSaveAs !== undefined) {
      const oldSuggestedPath = session.suggestSaveAs
      const suggestedDirectory = dirname(oldSuggestedPath)
      const isTaken = async (candidate: string): Promise<boolean> =>
        candidate !== oldSuggestedPath &&
        ((await stat(candidate)
          .then(() => true)
          .catch(() => false)) ||
          drafts.taken(candidate))
      let suggestedPath = join(suggestedDirectory, `${baseName}.xlsx`)
      for (let suffix = 2; (await isTaken(suggestedPath)) && suffix < 100; suffix++) {
        suggestedPath = join(suggestedDirectory, `${baseName}-${suffix}.xlsx`)
      }
      if (suggestedPath === oldSuggestedPath || (await isTaken(suggestedPath))) {
        return { renamed: false }
      }
      if (
        session.unsavedNew &&
        !(await drafts.retarget(oldSuggestedPath, suggestedPath))
      ) {
        return { renamed: false }
      }
      session.suggestSaveAs = suggestedPath
      const name = basename(suggestedPath)
      ctx.emit?.('workbook:renamed', name)
      return { renamed: true, name }
    }

    const oldPath = session.path
    const directory = dirname(oldPath)
    let targetPath = join(directory, `${baseName}.xlsx`)
    for (
      let suffix = 2;
      (await stat(targetPath)
        .then(() => true)
        .catch(() => false)) && suffix < 100;
      suffix++
    ) {
      targetPath = join(directory, `${baseName}-${suffix}.xlsx`)
    }
    if (
      targetPath === oldPath ||
      (await stat(targetPath)
        .then(() => true)
        .catch(() => false))
    ) {
      return { renamed: false }
    }
    try {
      await rename(oldPath, targetPath)
    } catch {
      return { renamed: false }
    }
    session.path = targetPath
    if (session.restoreTarget === oldPath) session.restoreTarget = targetPath
    session.file = { ...session.file, path: targetPath, name: basename(targetPath) }
    drafts.forgetName(oldPath)
    const finalPath = await notifyFileOpened(ctx, targetPath)
    if (finalPath !== targetPath) {
      session.path = finalPath
      session.file = { ...session.file, path: finalPath, name: basename(finalPath) }
    }
    await core.paths.moved(oldPath, finalPath)
    options.library.replaceRecentFile(oldPath, finalPath)
    picker.show(ctx,session.id,finalPath)
    options.library.recordRecentFile(finalPath)
    const name = basename(finalPath)
    ctx.emit?.('workbook:renamed', name)
    return { renamed: true, name }
  })
  core.register('shell:read-local-image', async (params, ctx) => {
    const input = asRecord(params)
    if (typeof input?.path !== 'string' || input.path.length === 0) {
      throw new Error('Invalid local image request.')
    }
    const candidate = input.path.startsWith('~/')
      ? join(homedir(), input.path.slice(2))
      : input.path
    if (!isAbsolute(candidate)) throw new Error('The image path must be absolute.')
    if (options.canReadLocalImage?.(ctx, candidate) !== true) {
      throw new Error('This renderer has not been granted access to the image.')
    }
    const info = await stat(candidate).catch(() => null)
    if (!info?.isFile()) throw new Error('Image file not found.')
    if (info.size > 20 * 1024 * 1024) throw new Error('Image exceeds the 20 MB limit.')
    const bytes = await readFile(candidate)
    const mediaType = sniffImageType(bytes)
    if (!mediaType) throw new Error('Unsupported image type.')
    return { mediaType, base64: bytes.toString('base64') }
  })
  core.register('sheets:capture-screen-sources', (_params, ctx) =>
    ctx.screenCapture?.sources() ?? { status: 'denied', sources: [] },
  )
  core.register('sheets:capture-screen-source', (input, ctx) => ctx.screenCapture?.capture(input) ?? null)

  core.register('workbook:read-pivot-definition', async (params, ctx) => {
    const input = asRecord(params)
    const session = getSession(rendererState(ctx), params)
    if (
      typeof input?.path !== 'string' ||
      typeof input.cachePath !== 'string' ||
      !/^xl\/pivotTables\/[^/]+\.xml$/.test(input.path) ||
      !/^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/.test(input.cachePath)
    ) {
      throw new Error('Invalid pivot definition request.')
    }
    const [pivotXml, cacheXml] = await Promise.all([
      readArchiveEntryText(client, session.snapshotPath, input.path),
      readArchiveEntryText(client, session.snapshotPath, input.cachePath),
    ])
    return parsePivotDefinition(pivotXml, cacheXml)
  })

  core.register('workbook:read-slicer-state', async (params, ctx) => {
    const session = getSession(rendererState(ctx), params)
    const manifest = manifestNamesSchema.parse(await client.archiveManifest(session.snapshotPath))
    const names = manifest.entries.map((entry) => entry.name)
    if (!names.some((name) => /^xl\/(?:slicers|timelines)\/[^/]+\.xml$/.test(name))) return []
    const wanted = names.filter(
      (name) =>
        name === 'xl/workbook.xml' ||
        name === 'xl/_rels/workbook.xml.rels' ||
        /^xl\/(?:slicers|timelines|slicerCaches|timelineCaches|pivotTables)\/[^/]+\.xml$/.test(
          name,
        ) ||
        /^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/.test(name) ||
        /^xl\/worksheets\/(?:_rels\/)?[^/]+\.xml(?:\.rels)?$/.test(name),
    )
    const texts = await readArchiveEntriesText(client, session.snapshotPath, wanted)
    return parseSlicerState({
      paths: async () => names,
      readText: async (path) => {
        const text = texts.get(path)
        if (text === undefined) throw new Error('Workbook is missing ' + path + '.')
        return text
      },
    })
  })

  core.register('workbook:read-redactions', async (params, ctx) => {
    const session = getSession(rendererState(ctx), params)
    return readWorkbookRedactionPart(client, session.snapshotPath)
  })

  core.register('workbook:read-queries', async (params, ctx) => {
    const session = getSession(rendererState(ctx), params)
    const manifest = manifestNamesSchema.parse(await client.archiveManifest(session.snapshotPath))
    const names = new Set(manifest.entries.map((entry) => entry.name))
    return listWorkbookQueries((path) =>
      names.has(path)
        ? readArchiveEntryText(client, session.snapshotPath, path)
        : Promise.resolve(undefined),
    )
  })

  core.register('workbook:list-connections', async (params, ctx) => {
    const session = getSession(rendererState(ctx), params)
    const manifest = manifestNamesSchema.parse(await client.archiveManifest(session.snapshotPath))
    const names = new Set(manifest.entries.map((entry) => entry.name))
    const readPart = (path: string): Promise<string | undefined> =>
      names.has(path)
        ? readArchiveEntryText(client, session.snapshotPath, path)
        : Promise.resolve(undefined)
    return { connections: await refreshableQueriesOf(readPart) }
  })
  core.register('workbook:refresh-connection', async (params, ctx) => {
    const input = asRecord(params)
    const session = getSession(rendererState(ctx), params)
    if (typeof input?.connectionId !== 'string' || input.sessionId !== session.id) {
      throw new Error('Invalid workbook refresh request.')
    }
    const connectionsXml = await readArchiveEntryText(
      client,
      session.snapshotPath,
      'xl/connections.xml',
    ).catch(() => undefined)
    const source = await connectionSourceOf(
      async (path) => (path === 'xl/connections.xml' ? connectionsXml : undefined),
      input.connectionId,
    )
    if (!source) throw new Error('This workbook has no refreshable web query with that id.')
    const table = await fetchRemoteTable(source)
    if (!table) throw new Error('Could not read a table from that address.')
    return { headers: [...table.headers], rows: table.rows.map((row) => [...row]) }
  })

  core.register('workbook:list-external-links', async (params, ctx) => {
    const session = getSession(rendererState(ctx), params)
    return client.listExternalLinks({ path: session.path })
  })

  core.register('workbook:update-external-links', async (params, ctx) => {
    const session = getSession(rendererState(ctx), params)
    const result = await client.updateExternalLinks({ path: session.path })
    session.sha256 = await hashFile(session.path)
    session.file = {
      ...session.file,
      sha256: session.sha256,
      fileBytes: (await stat(session.path)).size,
    }
    return result
  })

  core.register('workbook:read-external-link-usage', async (params, ctx) => {
    const session = getSession(rendererState(ctx), params)
    return client.readExternalLinkUsage({ path: session.path })
  })

  core.register('workbook:recalc', async (params, ctx) => {
    const input = asRecord(params)
    const session = getSession(rendererState(ctx), params)
    if (!Array.isArray(input?.edits) || !Array.isArray(input.reads)) {
      throw new Error('Invalid workbook recalculation request.')
    }
    const sheetName = (sheetId: unknown): string => {
      if (typeof sheetId !== 'string') throw new Error('Invalid worksheet id for recalculation.')
      const name = session.sheetNames.get(sheetId)
      if (!name) throw new Error('Unknown sheet for recalculation: ' + sheetId)
      return name
    }
    const result = asRecord(
      await client.recalcCells({
        path: session.snapshotPath,
        edits: input.edits.map((raw) => {
          const edit = asRecord(raw)
          if (
            !edit ||
            typeof edit.input !== 'string' ||
            typeof edit.row !== 'number' ||
            typeof edit.column !== 'number'
          ) {
            throw new Error('Invalid workbook recalculation edit.')
          }
          return {
            sheet: sheetName(edit.sheetId),
            row: edit.row,
            column: edit.column,
            input: edit.input,
          }
        }),
        reads: input.reads.map((raw) => {
          const read = asRecord(raw)
          const range = asRecord(read?.range)
          if (
            !read ||
            !range ||
            !['startRow', 'endRow', 'startColumn', 'endColumn'].every((key) =>
              Number.isSafeInteger(range[key]),
            )
          ) {
            throw new Error('Invalid workbook recalculation read.')
          }
          return {
            sheet: sheetName(read.sheetId),
            range: {
              startRow: range.startRow as number,
              endRow: range.endRow as number,
              startColumn: range.startColumn as number,
              endColumn: range.endColumn as number,
            },
          }
        }),
      }),
    )
    if (!Array.isArray(result?.cells))
      throw new Error('The XLSX sidecar returned invalid recalculation data.')
    const idsByName = new Map([...session.sheetNames].map(([id, name]) => [name, id]))
    return {
      cells: result.cells.flatMap((raw) => {
        const cell = asRecord(raw)
        const sheetId = typeof cell?.sheet === 'string' ? idsByName.get(cell.sheet) : undefined
        if (
          !cell ||
          sheetId === undefined ||
          typeof cell.row !== 'number' ||
          typeof cell.column !== 'number' ||
          typeof cell.formatted !== 'string' ||
          typeof cell.isFormula !== 'boolean'
        )
          return []
        return [
          {
            sheetId,
            row: cell.row,
            column: cell.column,
            formatted: cell.formatted,
            ...(typeof cell.number === 'number' ? { number: cell.number } : {}),
            ...(cell.isError === true ? { isError: true } : {}),
            isFormula: cell.isFormula,
          },
        ]
      }),
    }
  })

  core.register('workbook:save-edits-begin', (params, ctx) => {
    const input = asRecord(params)
    if (
      typeof input?.sessionId !== 'string' ||
      typeof input.transferId !== 'string' ||
      typeof input.total !== 'number' ||
      !Number.isSafeInteger(input.total)
    ) {
      throw new Error('Invalid save transfer request.')
    }
    const state = rendererState(ctx)
    getSession(state, { sessionId: input.sessionId })
    state.saveTransfers.begin({
      sessionId: input.sessionId,
      transferId: input.transferId,
      total: input.total,
    })
  })

  core.register('workbook:save-edits-chunk', (params, ctx) => {
    const input = asRecord(params)
    if (
      typeof input?.sessionId !== 'string' ||
      typeof input.transferId !== 'string' ||
      typeof input.seq !== 'number' ||
      typeof input.editsJson !== 'string'
    ) {
      throw new Error('Invalid save transfer chunk.')
    }
    const state = rendererState(ctx)
    getSession(state, { sessionId: input.sessionId })
    state.saveTransfers.addChunk({
      sessionId: input.sessionId,
      transferId: input.transferId,
      seq: input.seq,
      editsJson: input.editsJson,
    })
  })

  core.register('workbook:save-edits-abort', (params, ctx) => {
    const input = asRecord(params)
    if (typeof input?.sessionId !== 'string' || typeof input.transferId !== 'string') return
    rendererState(ctx).saveTransfers.discard(input.transferId, input.sessionId)
  })

  core.register('sheets:get-number-locale', (_params, ctx) =>
    ctx.transport === 'electron'
      ? (options.numberLocale?.() ??
        process.env.GENOFFICE_NUMBER_LOCALE ??
        Intl.DateTimeFormat().resolvedOptions().locale)
      : (process.env.GENOFFICE_NUMBER_LOCALE ?? Intl.DateTimeFormat().resolvedOptions().locale),
  )
  core.register('workbook:save', async (params, ctx) => {
    const state = rendererState(ctx)
    const input = asRecord(params)
    const session = getSession(state, params)
    const recoveryOnly = input?.recoveryOnly === true
    if (session.file.readOnly === true) return { canceled: true }
    const editsInput =
      typeof input?.editsTransferId === 'string'
        ? state.saveTransfers.take(input.editsTransferId, session.id)
        : input?.edits
    if (
      !input ||
      !['save', 'save-as'].includes(String(input.mode)) ||
      input.sessionId !== session.id
    ) {
      return { canceled: true }
    }
    if (
      !Array.isArray(editsInput) ||
      editsInput.length > 10_000_000 ||
      !Array.isArray(input.structuralOps) ||
      input.structuralOps.length > 10_000 ||
      !Array.isArray(input.sheetOps) ||
      !Array.isArray(input.sheetOrder)
    ) {
      throw new Error('Invalid workbook save request.')
    }
    const edits: CellEdit[] = []
    for (const rawEdit of editsInput) {
      const edit = asRecord(rawEdit)
      if (
        !edit ||
        typeof edit.sheetId !== 'string' ||
        !session.sheetNames.has(edit.sheetId) ||
        !Number.isSafeInteger(edit.row) ||
        !Number.isSafeInteger(edit.column) ||
        typeof edit.writeValue !== 'boolean' ||
        !('value' in edit)
      ) {
        throw new Error('Invalid workbook cell edit.')
      }
      edits.push({
        sheetName: session.sheetNames.get(edit.sheetId)!,
        row: edit.row as number,
        column: edit.column as number,
        writeValue: edit.writeValue,
        cell: {
          value: edit.value as string | number | boolean | null,
          ...(typeof edit.formula === 'string' ? { formula: edit.formula } : {}),
        },
        ...(asRecord(edit.style) ? { style: edit.style as CellEdit['style'] } : {}),
        ...(Array.isArray(edit.rich) ? { rich: edit.rich as CellEdit['rich'] } : {}),
        ...(typeof edit.styleReset === 'boolean' ? { styleReset: edit.styleReset } : {}),
      })
    }

    const addedSheetNames = new Map<string, string>()
    const duplicateSources = new Map<string, string>()
    const renames: { sheetName: string; newName: string }[] = []
    const removals: string[] = []
    const hiddenChanges: { sheetName: string; hidden: boolean }[] = []
    const tabColorStates: { sheetName: string; color: string | null }[] = []
    let orderChanged = false
    const sheetOps = Array.isArray(input.sheetOps) ? input.sheetOps : []
    for (const rawOp of sheetOps) {
      const op = asRecord(rawOp)
      if (!op || typeof op.kind !== 'string') throw new Error('Invalid workbook sheet edit.')
      if (op.kind === 'reorder-sheets') {
        orderChanged = true
        continue
      }
      if (typeof op.sheetId !== 'string') throw new Error('Invalid workbook sheet id.')
      if (op.kind === 'add-sheet' || op.kind === 'duplicate-sheet') {
        if (typeof op.name !== 'string') throw new Error('Invalid new worksheet name.')
        addedSheetNames.set(op.sheetId, op.name)
        if (op.kind === 'duplicate-sheet') {
          const sourceSheetName = session.sheetNames.get(String(op.sourceSheetId))
          if (!sourceSheetName) throw new Error('Unknown duplicate source worksheet.')
          duplicateSources.set(op.sheetId, sourceSheetName)
        }
        continue
      }
      const sheetName = session.sheetNames.get(op.sheetId)
      if (!sheetName) throw new Error('Unknown worksheet.')
      if (op.kind === 'rename-sheet') {
        if (typeof op.newName !== 'string') throw new Error('Invalid worksheet name.')
        renames.push({ sheetName, newName: op.newName })
      } else if (op.kind === 'remove-sheet') {
        removals.push(sheetName)
      } else if (op.kind === 'set-sheet-hidden') {
        if (typeof op.hidden !== 'boolean') throw new Error('Invalid worksheet visibility.')
        hiddenChanges.push({ sheetName, hidden: op.hidden })
      } else if (op.kind === 'set-sheet-tab-color') {
        tabColorStates.push({
          sheetName,
          color: typeof op.color === 'string' ? op.color : null,
        })
      } else {
        throw new Error('Unsupported workbook sheet edit.')
      }
    }
    const renameByOriginal = new Map(renames.map((rename) => [rename.sheetName, rename.newName]))
    const resolveSheetName = (sheetId: string): string => {
      const name = addedSheetNames.get(sheetId) ?? session.sheetNames.get(sheetId)
      if (!name) throw new Error('Unknown worksheet.')
      return name
    }
    let sheetPlan: SheetEditPlan | undefined
    if (sheetOps.length > 0) {
      const order = input.sheetOrder.map((id) => {
        if (typeof id !== 'string') throw new Error('Invalid workbook tab order.')
        const original = resolveSheetName(id)
        return addedSheetNames.has(id) ? original : (renameByOriginal.get(original) ?? original)
      })
      sheetPlan = {
        renames,
        additions: [...addedSheetNames].map(([sheetId, name]) => ({
          name,
          sourceSheetName: duplicateSources.get(sheetId),
        })),
        removals,
        hiddenChanges,
        orderChanged,
        order,
      }
    }

    const structuralOps: SheetStructuralOps[] = []
    for (const rawOp of input.structuralOps) {
      const op = asRecord(rawOp)
      if (!op || typeof op.sheetId !== 'string')
        throw new Error('Invalid workbook structural edit.')
      const sheetName = session.sheetNames.get(op.sheetId)
      if (!sheetName) throw new Error('Unknown worksheet.')
      const { sheetId: _sheetId, ...operation } = op
      structuralOps.push({
        sheetName,
        ops: [operation as unknown as SheetStructuralOps['ops'][number]],
      })
    }
    const csvInPlace =
      session.csvSourcePath !== undefined &&
      input.mode === 'save' &&
      typeof input.csvContent === 'string'
    if (
      recoveryOnly &&
      (session.password ||
        session.csvSourcePath ||
        (session.suggestSaveAs !== undefined && !session.unsavedNew) ||
        (session.restoreTarget !== undefined && !session.emptySource) ||
        session.automaticRecoveryDisabled)
    ) {
      return { ok: false }
    }
    const implicitSaveAs =
      session.suggestSaveAs !== undefined && (!session.unsavedNew || input.quiet !== true) && input.mode === 'save' && !recoveryOnly
    const recoveryKey = session.unsavedNew
      ? session.suggestSaveAs!
      : session.emptySource
        ? (session.restoreTarget ?? session.path)
        : session.path
    let selectedByDialog = false
    let targetPath = recoveryOnly
      ? recoveryPathFor(options.userDataDir, recoveryKey)
      : session.restoreTarget !== undefined && input.mode === 'save'
        ? session.restoreTarget
        : typeof input.targetPath === 'string'
          ? resolve(input.targetPath)
          : session.path
    if (typeof input.targetPath === 'string') {
      if (input.mode !== 'save-as') throw new Error('An explicit save path needs Save As.')
      if (!isAbsolute(input.targetPath)) throw new Error('Save path must be absolute.')
      targetPath = /\.xlsx$/i.test(input.targetPath) ? input.targetPath : `${input.targetPath}.xlsx`
      targetPath = resolve(targetPath)
      if (options.canWriteSaveTarget?.(ctx, targetPath) !== true) {
        throw new Error('Save path was not authorized.')
      }
    }
    if (implicitSaveAs && typeof input.targetPath !== 'string') {
      const defaultPath = session.suggestSaveAs ?? session.restoreTarget ?? session.path
      const selection = await ctx.dialog?.showSaveDialog({
        title: 'Save workbook as',
        defaultPath,
        filters: [
          {
            name: 'Excel workbooks',
            extensions: [defaultPath.toLowerCase().endsWith('.xlsm') ? 'xlsm' : 'xlsx'],
          },
        ],
      })
      if (!selection || selection.canceled || !selection.filePath) return { canceled: true }
      targetPath = resolve(selection.filePath)
      selectedByDialog = true
    }
    if (
      targetPath !== session.path &&
      input.mode !== 'save-as' &&
      !recoveryOnly &&
      !implicitSaveAs &&
      !csvInPlace
    ) {
      throw new Error('An explicit workbook path needs Save As.')
    }
    if (input.mode === 'save-as' && typeof input.targetPath !== 'string' && !recoveryOnly) {
      const defaultPath = session.restoreTarget ?? session.suggestSaveAs ?? session.path
      const macroEnabled = defaultPath.toLowerCase().endsWith('.xlsm')
      const selection = await ctx.dialog?.showSaveDialog({
        title: 'Save workbook as',
        defaultPath,
        filters: macroEnabled
          ? [{ name: 'Excel workbooks', extensions: ['xlsm'] }]
          : [
              { name: 'Excel workbooks', extensions: ['xlsx'] },
              { name: 'CSV files', extensions: ['csv'] },
            ],
      })
      if (!selection || selection.canceled || !selection.filePath) return { canceled: true }
      targetPath = resolve(selection.filePath)
      selectedByDialog = true
    }
    if ((input.mode === 'save-as' || implicitSaveAs) && !/\.xlsx?m?$/i.test(targetPath)) {
      targetPath += extname(targetPath) ? '' : '.xlsx'
    }
    if (input.mode === 'save-as' && selectedByDialog && targetPath.toLowerCase().endsWith('.csv')) {
      state.csvExportGrants.add(targetPath)
      return { canceled: true, csvSaveAsPath: targetPath }
    }
    if (csvInPlace) {
      const csvSha = await hashFile(session.csvSourcePath!).catch(() => null)
      if (csvSha && session.csvSourceSha && csvSha !== session.csvSourceSha) {
        throw new Error('The workbook changed outside GenOffice.')
      }
      targetPath = join(
        session.importTempDir ?? dirname(session.snapshotPath),
        randomUUID() + '.xlsx',
      )
    }
    if (targetPath === session.path) {
      const current = await hashFile(session.path).catch(() => null)
      if (current && current !== session.sha256)
        throw new Error('The workbook changed outside GenOffice.')
    } else if (
      (await stat(targetPath)
        .then(() => true)
        .catch(() => false)) &&
      input.overwrite !== true &&
      typeof input.targetPath === 'string'
    ) {
      throw new Error('The selected workbook path already exists.')
    }
    await mkdir(dirname(targetPath), { recursive: true })
    const encryptedTempDir = session.password
      ? await mkdtemp(join(dirname(targetPath), '.genoffice-save-'))
      : null
    const plainTargetPath = encryptedTempDir ? join(encryptedTempDir, 'workbook.xlsx') : targetPath
    let mutation: Awaited<ReturnType<typeof saveWorkbookViaSidecar>>
    let nextSnapshot = ''
    try {
      mutation = await saveWorkbookViaSidecar({
        client,
        sourcePath: session.snapshotPath,
        targetPath: plainTargetPath,
        edits,
        structuralOps,
        sheetPlan,
        bulkConstantFills: Array.isArray(input.bulkConstantFills)
          ? input.bulkConstantFills.map((rawFill) => {
              const fill = asRecord(rawFill)
              if (!fill || typeof fill.sheetId !== 'string') throw new Error('Invalid range fill.')
              const { sheetId, ...rest } = fill
              return { sheetName: resolveSheetName(sheetId), ...rest }
            })
          : [],
        chartEdits: Array.isArray(input.chartEdits) ? input.chartEdits : [],
        visualEdits: Array.isArray(input.visualEdits) ? input.visualEdits : [],
        tabColorStates,
        filterStates: mapSheetState(input.filterStates, resolveSheetName, 'filter'),
        cfStates: mapSheetState(input.cfStates, resolveSheetName, 'rules'),
        dvStates: mapSheetState(input.dvStates, resolveSheetName, 'rules'),
        hyperlinkEdits: mapHyperlinkEdits(input.hyperlinkEdits, resolveSheetName),
        definedNamesState: input.definedNamesState ?? null,
        themeState: input.themeState ?? null,
        workbookProtectionState: input.workbookProtectionState ?? null,
        sheetProtections: mapSheetState(input.sheetProtections, resolveSheetName),
        protectedRangeStates: mapSheetState(input.protectedRangeStates, resolveSheetName, 'ranges'),
        pageSetupStates: mapSheetState(input.pageSetupStates, resolveSheetName),
        noteStates: mapSheetState(input.noteStates, resolveSheetName, 'notes'),
        visualAdditions: mapSheetState(input.visualAdditions, resolveSheetName),
        cellImageAdditions: mapSheetState(input.cellImageAdditions, resolveSheetName),
        cellImageRemovals: mapSheetState(input.cellImageRemovals, resolveSheetName),
        tableAdditions: mapTableAdditions(input.tableAdditions, resolveSheetName),
        tableEdits: mapSheetState(input.tableEdits, resolveSheetName),
        pivotAdditions: mapPivotAdditions(input.pivotAdditions, resolveSheetName),
        sparklineAdditions: mapSheetState(input.sparklineAdditions, resolveSheetName),
        slicerState: mapSlicerState(input.slicerState, resolveSheetName),
        formulaValues: mapFormulaValues(input.formulaValues, resolveSheetName),
        pivotCacheRefreshPaths: Array.isArray(input.pivotCacheRefreshPaths)
          ? input.pivotCacheRefreshPaths
          : [],
        pivotRefreshUpdates: mapPivotRefreshUpdates(input.pivotRefreshUpdates, resolveSheetName),
        redactionStates: input.redactionStates ?? null,
        externalLinkOps: input.externalLinkOps ?? null,
      } as unknown as Parameters<typeof saveWorkbookViaSidecar>[0])
      if (session.password) {
        const encrypted = await encryptOoxml(await readFile(plainTargetPath), session.password)
        await atomicWriteFile(targetPath, encrypted)
      }
      if (csvInPlace) {
        const csvPath = session.csvSourcePath!
        await atomicWriteFile(
          csvPath,
          Buffer.concat([
            Buffer.from([0xef, 0xbb, 0xbf]),
            Buffer.from(input.csvContent as string, 'utf8'),
          ]),
        )
        const csvDigest = await hashFile(csvPath)
        const csvInfo = await stat(csvPath)
        const reopened = asRecord(
          await client.open(targetPath, options.language(), undefined, true),
        )
        const reopenedId = reopened?.sessionId
        const reopenedSheets = Array.isArray(reopened?.sheets) ? reopened.sheets : []
        if (typeof reopenedId !== 'string' || !reopenedSheets.length) {
          throw new Error('The XLSX sidecar returned an invalid workbook session.')
        }
        const recoveryDisabled = automaticRecoveryDisabled(reopenedSheets)
        await client.close(session.id).catch(() => {})
        await rm(session.snapshotPath, { force: true }).catch(() => {})
        const sheetNames = new Map<string, string>()
        for (const rawSheet of reopenedSheets) {
          const sheet = asRecord(rawSheet)
          if (typeof sheet?.id === 'string' && typeof sheet.name === 'string') {
            sheetNames.set(sheet.id, sheet.name)
          }
        }
        const file = {
          ...reopened,
          name: basename(csvPath),
          path: csvPath,
          sha256: csvDigest,
          fileBytes: csvInfo.size,
          readOnly: false,
          csvPath,
          passwordProtected: false,
          needsSaveAs: false,
          restoredFromRecovery: false,
          automaticRecoveryDisabled: recoveryDisabled,
        }
        state.sessions.delete(session.id)
        state.sessions.set(reopenedId, {
          ...session,
          id: reopenedId,
          snapshotPath: targetPath,
          sha256: csvDigest,
          file,
          sheetNames,
          csvSourceSha: csvDigest,
          automaticRecoveryDisabled: recoveryDisabled,
        })
        picker.show(ctx,reopenedId,csvPath)
        options.library.recordRecentFile(csvPath)
        return { canceled: false, file, touchedEntries: mutation.touchedEntries }
      }
      if (recoveryOnly) {
        return { ok: true, touchedEntries: mutation.touchedEntries }
      }
      const quietUnsavedNew =
        targetPath === session.path && session.unsavedNew === true && input.quiet === true
      const keepsSession =
        input.keepSession === true &&
        input.mode === 'save' &&
        input.quiet === true &&
        targetPath === session.path &&
        session.suggestSaveAs === undefined &&
        session.csvSourcePath === undefined &&
        session.restoreTarget === undefined &&
        session.password === undefined
      const savedDigest = await hashFile(targetPath)
      const savedInfo = await stat(targetPath)
      if (keepsSession) {
        session.sha256 = savedDigest
        session.file = { ...session.file, sha256: savedDigest, fileBytes: savedInfo.size }
        await forgetRecovery(options.userDataDir, targetPath)
        return {
          canceled: false,
          sessionKept: true as const,
          touchedEntries: mutation.touchedEntries,
        }
      }
      await forgetRecovery(options.userDataDir, targetPath)
      if (session.restoreTarget !== undefined) {
        await forgetRecovery(options.userDataDir, session.restoreTarget)
      }
      if (session.unsavedNew && session.suggestSaveAs && !quietUnsavedNew) {
        await drafts.forget(session.suggestSaveAs)
      }
      if (quietUnsavedNew && session.suggestSaveAs) {
        const recoveryCopy = recoveryPathFor(options.userDataDir, session.suggestSaveAs)
        try {
          await mkdir(dirname(recoveryCopy), { recursive: true })
          await copyFile(targetPath, recoveryCopy)
          await drafts.remember(session.suggestSaveAs)
        } catch (error) {
          console.warn('[sheets] recovery copy of an unsaved new workbook failed:', error)
        }
      }
      nextSnapshot = join(snapshotDir, randomUUID() + extname(targetPath).toLowerCase())
      await copyFile(plainTargetPath, nextSnapshot)
      await closeSession(state, session.id, quietUnsavedNew)
      const opened = asRecord(await client.open(nextSnapshot, options.language(), undefined, true))
      const openedSheets = Array.isArray(opened?.sheets) ? opened.sheets : []
      if (typeof opened?.sessionId !== 'string' || !openedSheets.length) {
        throw new Error('The XLSX sidecar returned an invalid workbook session.')
      }
      const recoveryDisabled = automaticRecoveryDisabled(openedSheets)
      const digest = await hashFile(targetPath)
      const file = {
        ...opened,
        name: basename(targetPath),
        path: targetPath,
        sha256: digest,
        fileBytes: (await stat(targetPath)).size,
        readOnly: false,
        restoredFromRecovery: false,
        automaticRecoveryDisabled: recoveryDisabled,
        needsSaveAs: quietUnsavedNew && session.suggestSaveAs !== undefined,
        ...(quietUnsavedNew ? { unsavedNew: true } : {}),
      }
      const sheetNames = new Map<string, string>()
      for (const rawSheet of openedSheets) {
        const sheet = asRecord(rawSheet)
        if (typeof sheet?.id === 'string' && typeof sheet.name === 'string') {
          sheetNames.set(sheet.id, sheet.name)
        }
      }
      state.sessions.set(opened.sessionId, {
        id: opened.sessionId,
        path: targetPath,
        snapshotPath: nextSnapshot,
        sha256: digest,
        file,
        sheetNames,
        automaticRecoveryDisabled: recoveryDisabled,
        ...(quietUnsavedNew
          ? {
              ...(session.importTempDir === undefined
                ? {}
                : { importTempDir: session.importTempDir }),
              ...(session.suggestSaveAs === undefined
                ? {}
                : { suggestSaveAs: session.suggestSaveAs }),
              unsavedNew: true,
            }
          : {}),
      })
      const finalPath = quietUnsavedNew ? targetPath : await notifyFileOpened(ctx, targetPath)
      const finalFile =
        finalPath === targetPath ? file : { ...file, path: finalPath, name: basename(finalPath) }
      if (finalPath !== targetPath) {
        const current = state.sessions.get(opened.sessionId)
        if (current) {
          current.path = finalPath
          current.file = finalFile
        }
      }
      if (!quietUnsavedNew) {
        picker.show(ctx,opened.sessionId,finalPath)
        options.library.recordRecentFile(finalPath)
      }
      return { canceled: false, file: finalFile, touchedEntries: mutation.touchedEntries }
    } catch (error) {
      if (nextSnapshot) await rm(nextSnapshot, { force: true }).catch(() => {})
      throw error
    } finally {
      if (encryptedTempDir)
        await rm(encryptedTempDir, { recursive: true, force: true }).catch(() => {})
    }
  })
  core.register('workbook:write-recovery', async (params, ctx) => {
    const input = asRecord(params)
    if (!input) return { ok: false }
    const state = rendererState(ctx)
    const session = getSession(state, input)
    const result = asRecord(
      await core.invoke(
        'workbook:save',
        { ...input, mode: 'save', quiet: true, recoveryOnly: true },
        ctx,
      ),
    )
    if (result?.ok === true && session.unsavedNew && session.suggestSaveAs) {
      await drafts.remember(session.suggestSaveAs)
    }
    return { ok: result?.ok === true }
  })
  core.register(API_METHODS.workbookExportPdf, async (params, ctx): Promise<WorkbookPdfResult> => {
    const input = asRecord(params)
    const pageSize = input ? asRecord(input.pageSize) : null
    if (
      !input ||
      (input.sessionId !== null && typeof input.sessionId !== 'string') ||
      typeof input.fileName !== 'string' ||
      typeof input.html !== 'string' ||
      typeof input.landscape !== 'boolean' ||
      typeof input.scale !== 'number' ||
      !Number.isFinite(input.scale) ||
      input.scale <= 0 ||
      (typeof input.pageSize !== 'string' &&
        (!pageSize ||
          typeof pageSize.width !== 'number' ||
          typeof pageSize.height !== 'number' ||
          pageSize.width <= 0 ||
          pageSize.height <= 0)) ||
      !asRecord(input.margins) ||
      !['top', 'bottom', 'left', 'right'].every(
        (key) => typeof asRecord(input.margins)?.[key] === 'number',
      )
    ) {
      throw new Error('Invalid workbook PDF export request.')
    }
    const request = input as unknown as WorkbookPdfRequest
    const state = rendererState(ctx)
    const { sessionId } = request
    const background = ctx.headlessExport?.editor === 'sheets' ||
      (ctx.transport === 'electron' && typeof ctx.senderId === 'number' && options.isHeadlessExport?.(ctx.senderId) === true)
    if (sessionId === null) {
      if (state.sessions.size || ctx.headlessExport || background || request.outPath !== undefined) {
        throw new Error('A workbook session is required for this PDF export.')
      }
    } else {
      getSession(state, { sessionId })
    }
    const isCurrent = () => !ctx.signal?.aborted && renderers.get(state.key) === state &&
      (sessionId === null ? !state.sessions.size : state.sessions.has(sessionId))
    if (!options.renderPdf) throw new Error('Workbook PDF rendering is unavailable.')

    const part = request.part
    if (
      part &&
      (typeof part.id !== 'string' ||
        part.id.length === 0 ||
        !Number.isSafeInteger(part.index) ||
        !Number.isSafeInteger(part.count) ||
        part.count < 1 ||
        part.index < 0 ||
        part.index >= part.count)
    ) {
      throw new Error('Invalid workbook PDF export part.')
    }
    const running = part && part.index > 0 ? state.pdfExports.get(sessionId) : undefined
    if (part && part.index > 0 && (!running || running.id !== part.id ||
      running.count !== part.count || running.parts.length !== part.index)) {
      throw new Error('PDF export part out of order.')
    }
    // Take the pending pages before awaiting the renderer so a repeated part cannot append twice.
    state.pdfExports.delete(sessionId)
    let filePath = running?.path
    if (!filePath) {
      let selectedPath: string | null | undefined
      if (background) {
        if (!request.outPath) return { canceled: true }
        const target = resolve(request.outPath)
        const allowed = ctx.headlessExport
          ? target === ctx.headlessExport.outputPath
          : options.canExportPdfPath?.(ctx, target)
        if (!allowed || !target.toLowerCase().endsWith('.pdf')) return { canceled: true }
        selectedPath = target
      } else if (ctx.transport === 'electron' && options.choosePdfExportPath) {
        selectedPath = await options.choosePdfExportPath(ctx, request.fileName)
      } else {
        const selection = await ctx.dialog?.showSaveDialog({
          defaultPath: request.fileName,
          filters: [{ name: 'PDF', extensions: ['pdf'] }],
        })
        if (!selection?.canceled) selectedPath = selection?.filePath
      }
      if (!selectedPath || !isCurrent()) return { canceled: true }
      filePath = resolve(
        selectedPath.toLowerCase().endsWith('.pdf') ? selectedPath : selectedPath + '.pdf',
      )
    }
    let rendered = await options.renderPdf(ctx, request)
    if (!isCurrent()) return { canceled: true }
    if (part && part.count > 1) {
      const job = running ?? {
        path: filePath,
        id: part.id,
        count: part.count,
        parts: [],
      }
      job.parts.push(rendered)
      if (part.index < part.count - 1) {
        state.pdfExports.set(sessionId, job)
        return { canceled: false, path: filePath }
      }
      rendered = await joinPdfs(job.parts)
      if (!isCurrent()) return { canceled: true }
    }
    await atomicWriteFile(filePath, rendered)
    if (!background) await options.onGeneratedFile?.(ctx, filePath)
    return { canceled: false, path: filePath }
  })
  core.register('workbook:export-csv', async (params, ctx) => {
    const input = asRecord(params)
    const state = rendererState(ctx)
    const session =
      typeof input?.sessionId === 'string'
        ? getSession(state, params)
        : state.sessions.size === 1
          ? [...state.sessions.values()][0]
          : undefined
    if (
      typeof input?.fileName !== 'string' ||
      input.fileName.length === 0 ||
      typeof input.content !== 'string' ||
      typeof input.hasFormulas !== 'boolean'
    ) {
      throw new Error('Invalid CSV export request.')
    }
    if (input.hasFormulas && ctx.dialog?.showMessageBox) {
      const warning = await ctx.dialog.showMessageBox({
        type: 'warning',
        message: 'This workbook contains formulas.',
        detail: 'Exporting to CSV keeps values and removes formulas.',
        buttons: ['Keep XLSX', 'Continue', 'Cancel'],
        defaultId: 0,
        cancelId: 2,
      })
      if (warning.response === 0) return { canceled: true, saveAsXlsxInstead: true }
      if (warning.response === 2) return { canceled: true }
    }
    let targetPath: string | undefined
    if (typeof input.targetPath === 'string') {
      targetPath = resolve(input.targetPath)
      const csvPath = targetPath.toLowerCase().endsWith('.csv') ? targetPath : `${targetPath}.csv`
      if (!state.csvExportGrants.delete(targetPath) && !state.csvExportGrants.delete(csvPath)) {
        throw new Error('CSV export path was not approved by a save dialog.')
      }
      targetPath = csvPath
    }
    if (!targetPath) {
      const selection = await ctx.dialog?.showSaveDialog({
        defaultPath: input.fileName,
        filters: [{ name: 'CSV files', extensions: ['csv'] }],
      })
      if (!selection || selection.canceled || !selection.filePath) return { canceled: true }
      targetPath = resolve(selection.filePath)
    }
    if (!targetPath.toLowerCase().endsWith('.csv')) targetPath += '.csv'
    await mkdir(dirname(targetPath), { recursive: true })
    await atomicWriteFile(
      targetPath,
      Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(input.content, 'utf8')]),
    )
    if (session?.csvSourcePath === targetPath) {
      const digest=await hashFile(targetPath).catch(()=>null)
      if(digest)session.csvSourceSha=digest
    }
    return { canceled: false, path: targetPath }
  })
  core.register('workbook:close', async (params, ctx) => {
    const state = rendererState(ctx)
    if (typeof params !== 'string') return
    await closeSession(state, params, false, true)
  })

  async function renameWorkbook(ctx:ApiContext,oldPath:string,newPath:string){
      const key=rendererStateKey(ctx)
      if(key===null)return false
      let matched=false
      for(const session of sessionsFor(ctx)){
        const next=sessionAfterRename(session,oldPath,newPath)
        if(!next)continue
        const suggestion=session.unsavedNew&&session.path===oldPath?session.suggestSaveAs:undefined
        drafts.moved(oldPath,newPath)
        Object.assign(session,next)
        if(session.file.path===oldPath)session.file={...session.file,path:newPath,name:basename(newPath)}
        picker.rename(key,session.id,newPath)
        matched=true
        if(suggestion){
          const to=join(dirname(suggestion),basename(newPath))
          if(to!==suggestion&&!drafts.taken(to)&&!(await stat(to).catch(()=>null))&&await drafts.retarget(suggestion,to))session.suggestSaveAs=to
        }
      }
      return matched
  }
  core.paths.observe(function* (){
    for(const {context,sessions} of renderers.values()){
      if(context.transport==='electron')continue
      const paths=new Set([...sessions.values()].flatMap(s=>[s.path,s.csvSourcePath,s.restoreTarget]))
      for(const path of paths)if(path)yield {path,move:async (target:string)=>{
        if(await renameWorkbook(context,path,target))context.emit?.('workbook:renamed',basename(target))
      }}
    }
  })
  return {
    workbookPaths:ctx=>sessionsFor(ctx).flatMap(s=>[s.path,...(s.csvSourcePath?[s.csvSourcePath]:[]),...(s.restoreTarget?[s.restoreTarget]:[])]),
    unsavedNewPaths:ctx=>sessionsFor(ctx).flatMap(s=>s.unsavedNew&&s.suggestSaveAs?[s.suggestSaveAs]:[]),
    drafts,
    renameWorkbook,
    resolvePath: (context, sessionId) => {
      const key = rendererStateKey(context)
      if (key === null) return null
      return renderers.get(key)?.sessions.get(sessionId)?.path ?? null
    },
    close: async () => {
      await Promise.all([...renderers.keys()].map((rendererId) => closeRenderer(rendererId)))
      await drafts.close()
      client.stop()
    },
  }
}
