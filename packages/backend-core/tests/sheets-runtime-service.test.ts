import { existsSync, mkdtempSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { csvToXlsxBufferForOpen } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import { PDFDocument } from 'pdf-lib'
import { createBackendCore, createLibraryStore, registerEditorRuntimeServices } from '../src'

describe('Sheets shared runtime service', () => {
  let tempDirs: string[] = []

  afterEach(() => {
    for (const dir of tempDirs) rmSync(dir, { recursive: true, force: true })
    tempDirs = []
  })

  it('creates CSV and XLSX AI documents in the shared runtime with unique safe paths', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-create-'))
    tempDirs.push(dir)
    const library = createLibraryStore({
      recentPath: join(dir, 'recent.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'settings.json'),
    })
    const core = createBackendCore()
    const opened: string[] = []
    const runtime = registerEditorRuntimeServices(core, {
      library,
      userDataDir: dir,
      defaultSaveDir: () => dir,
      onSheetsGeneratedFile: (_context, path) => {
        opened.push(path)
      },
      authorName: () => 'Test Author',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: join(dir, 'unused-sidecar'),
      language: () => 'en',
    })
    const context = { transport: 'web' as const, senderId: 7330 }
    try {
      const csv = (await core.invoke(
        'workbook:create-document',
        {
          type: 'csv',
          title: '../Quarterly',
          content: 'name,value\nalpha,1',
        },
        context,
      )) as { ok: boolean; path: string }
      const xlsx = (await core.invoke(
        'workbook:create-document',
        {
          type: 'xlsx',
          title: '../Quarterly',
          content: 'name,value\nalpha,1',
          sheetName: 'Data',
        },
        context,
      )) as { ok: boolean; path: string }
      expect(csv.ok).toBe(true)
      expect(xlsx.ok).toBe(true)
      expect(csv.path).toBe(join(dir, '.._Quarterly.csv'))
      expect(xlsx.path).toBe(join(dir, '.._Quarterly.xlsx'))
      expect(readFileSync(csv.path).subarray(0, 3)).toEqual(Buffer.from([0xef, 0xbb, 0xbf]))
      expect(readFileSync(xlsx.path).subarray(0, 2).toString()).toBe('PK')
      expect(opened).toEqual([csv.path, xlsx.path])
    } finally {
      await runtime.close()
    }
  })

  it('validates external links in core and delegates opening to the host', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-external-url-'))
    tempDirs.push(dir)
    const library = createLibraryStore({
      recentPath: join(dir, 'recent.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'settings.json'),
    })
    const core = createBackendCore()
    const runtime = registerEditorRuntimeServices(core, {
      library,
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      uniquePath: (folder, fileName) => join(folder, fileName),
      sidecarPath: join(dir, 'unused-sidecar'),
      language: () => 'en',
    })
    const opened: string[] = []
    try {
      await core.invoke('shell:open-external', ' https://example.com/path ', {
        transport: 'web',
        openExternal: (url) => {
          opened.push(url)
        },
      })
      expect(opened).toEqual(['https://example.com/path'])
      await expect(
        core.invoke('shell:open-external', 'javascript:alert(1)', {
          transport: 'web',
          openExternal: (url) => {
            opened.push(url)
          },
        }),
      ).rejects.toThrow('Only http(s) links can be opened.')
      expect(opened).toEqual(['https://example.com/path'])
    } finally {
      await runtime.close()
    }
  })

  it('uses the shared dialog capability for the first CSV format decision', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-csv-confirm-'))
    tempDirs.push(dir)
    const library = createLibraryStore({
      recentPath: join(dir, 'recent.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'settings.json'),
    })
    const core = createBackendCore()
    const runtime = registerEditorRuntimeServices(core, {
      library,
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: join(dir, 'unused-sidecar'),
      language: () => 'en',
      sheetsCsvSaveConfirmLabels: () => ({
        message: 'Keep CSV?',
        detail: 'Values only.',
        continue: 'CSV',
        keepXlsx: 'XLSX',
        cancel: 'Cancel',
      }),
    })
    const seen: unknown[] = []
    const context = {
      transport: 'web' as const,
      senderId: 7335,
      dialog: {
        showMessageBox: async (options: unknown) => {
          seen.push(options)
          return { response: 1 }
        },
      },
    } as never
    try {
      await expect(core.invoke('workbook:csv-save-confirm', undefined, context)).resolves.toBe(
        'xlsx',
      )
      expect(seen).toEqual([
        expect.objectContaining({
          message: 'Keep CSV?',
          buttons: ['CSV', 'XLSX', 'Cancel'],
          defaultId: 0,
          cancelId: 2,
        }),
      ])
    } finally {
      await runtime.close()
    }
  })

  it('cancels a running CSV import and clears progress without publishing a session',async()=>{
    const dir=mkdtempSync(join(tmpdir(),'sheets-cancel-'))
    tempDirs.push(dir)
    const path=join(dir,'cancel.csv')
    writeFileSync(path,'a,b,c\n'.repeat(12000))
    const core=createBackendCore()
    const library=createLibraryStore({recentPath:join(dir,'recent.json'),starredPath:join(dir,'starred.json'),settingsPath:join(dir,'settings.json')})
    const runtime=registerEditorRuntimeServices(core,{library,userDataDir:dir,defaultSaveDir:()=>dir,authorName:()=>'',uniquePath:join,sidecarPath:join(dir,'not-started'),language:()=> 'en'})
    const progress:unknown[]=[]
    const context={transport:'electron' as const,senderId:93,emit:(channel:string,value:unknown)=>{
      if(channel!=='workbook:import-progress')return
      progress.push(value)
      if(value!==null)void core.invoke('workbook:cancel-import',undefined,context)
    }}
    try{
      await expect(core.invoke('workbook:select',undefined,{...context,dialog:{showOpenDialog:async()=>({canceled:false,filePaths:[path]}),showSaveDialog:async()=>({canceled:true}),showMessageBox:async()=>({response:0})}})).resolves.toBeNull()
      expect(progress).toEqual([expect.objectContaining({phase:expect.any(String)}),null])
      expect(runtime.sheets.workbookPaths(context)).toEqual([])
      expect(library.readRecentFiles()).toEqual([])
    }finally{await runtime.close()}
  })

  it('opens a delimited file, reads its shared session and saves CSV values back', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-runtime-'))
    tempDirs.push(dir)
    const repoRoot = resolve(process.cwd(), '..', '..')
    const sidecar = join(
      repoRoot,
      'apps',
      'sheets',
      'native',
      'xlsx-engine',
      'target',
      'release',
      process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar',
    )
    if (!existsSync(sidecar)) return

    const csvPath = join(dir, 'source.csv')
    writeFileSync(csvPath, 'name,value\nalpha,1\n')
    const library = createLibraryStore({
      recentPath: join(dir, 'recent.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'settings.json'),
    })
    const core = createBackendCore()
    const pdfPath = join(dir, 'exported.pdf')
    let pdfPass = 0
    const runtime = registerEditorRuntimeServices(core, {
      library,
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: sidecar,
      language: () => 'en',
      sheetsRenderPdf: async () => {
        pdfPass += 1
        const document = await PDFDocument.create()
        document.addPage([100, 100])
        return document.save()
      },
    })
    const context = {
      transport: 'web' as const,
      senderId: 7331,
      meta: { url: `/sheets/?path=${encodeURIComponent(csvPath)}` },
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showMessageBox: async () => ({ response: 0 }),
        showSaveDialog: async () => ({ canceled: false, filePath: pdfPath }),
      },
    }

    try {
      const file = (await core.invoke('workbook:select', undefined, context)) as {
        sessionId: string
        csvPath?: string
        sheets: Array<{ id: string }>
      }
      expect(file.csvPath).toBe(csvPath)
      expect(file.sheets).toHaveLength(1)

      const basePdfRequest = {
        sessionId: file.sessionId,
        fileName: 'exported.pdf',
        html: '<html><body>page</body></html>',
        landscape: false,
        pageSize: 'A4',
        margins: { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 },
        scale: 1,
        part: { id: 'two-pages', index: 1, count: 2 },
      }
      const untitled = { ...basePdfRequest, sessionId: null, part: undefined }
      const other = { ...context, senderId: 7332 }
      await expect(core.invoke('workbook:export-pdf', untitled, context)).rejects.toThrow('session')
      await expect(core.invoke('workbook:export-pdf', basePdfRequest, other)).rejects.toThrow()
      await expect(core.invoke('workbook:export-pdf', { ...untitled, outPath: pdfPath }, other)).rejects.toThrow('session')
      await expect(core.invoke('workbook:export-pdf', untitled, {
        ...other,
        dialog: { ...other.dialog, showSaveDialog: async () => ({ canceled: true, filePath: pdfPath }) },
      })).resolves.toEqual({ canceled: true })
      const job = { editor: 'sheets', format: 'pdf', outputPath: pdfPath, takeOutputPath: () => pdfPath } as const
      await expect(core.invoke('workbook:export-pdf', {
        ...basePdfRequest, part: undefined, outPath: join(dir, 'wrong.pdf'),
      }, { ...context, headlessExport: job })).resolves.toEqual({ canceled: true })
      expect(pdfPass).toBe(0)
      await expect(core.invoke('workbook:export-pdf', basePdfRequest, context)).rejects.toThrow(
        'out of order',
      )
      await expect(
        core.invoke(
          'workbook:export-pdf',
          { ...basePdfRequest, part: { ...basePdfRequest.part, index: 0 } },
          context,
        ),
      ).resolves.toEqual({ canceled: false, path: pdfPath })
      expect(existsSync(pdfPath)).toBe(false)
      await expect(core.invoke('workbook:export-pdf', basePdfRequest, context)).resolves.toEqual({
        canceled: false,
        path: pdfPath,
      })
      expect(pdfPass).toBe(2)
      const exportedPdf = await PDFDocument.load(readFileSync(pdfPath))
      expect(exportedPdf.getPageCount()).toBe(2)
      await expect(core.invoke('workbook:export-pdf', untitled, other)).resolves.toEqual({
        canceled: false, path: pdfPath,
      })
      expect((await PDFDocument.load(readFileSync(pdfPath))).getPageCount()).toBe(1)

      const range = (await core.invoke(
        'workbook:read-range',
        {
          sessionId: file.sessionId,
          sheetId: file.sheets[0]!.id,
          range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
        },
        context,
      )) as { cells?: unknown[] }
      expect(range.cells?.length).toBeGreaterThan(0)

      const saved = (await core.invoke(
        'workbook:save',
        {
          sessionId: file.sessionId,
          mode: 'save',
          csvContent: 'name,value\nalpha,2\n',
          edits: [],
          bulkConstantFills: [],
          structuralOps: [],
          sheetOps: [],
          sheetOrder: [],
          filterStates: [],
          hyperlinkEdits: [],
          cfStates: [],
          dvStates: [],
          pageSetupStates: [],
          noteStates: [],
          formulaValues: [],
          tableAdditions: [],
          tableEdits: [],
          pivotAdditions: [],
          chartEdits: [],
          visualEdits: [],
          visualAdditions: [],
          cellImageAdditions: [],
          cellImageRemovals: [],
          sparklineAdditions: [],
          pivotCacheRefreshPaths: [],
          pivotRefreshUpdates: [],
          sheetProtections: [],
          protectedRangeStates: [],
          redactionStates: null,
          slicerState: null,
          definedNamesState: null,
          themeState: null,
          workbookProtectionState: null,
          externalLinkOps: null,
        },
        context,
      )) as { file: { sessionId: string } }
      const activeSessionId = saved.file.sessionId

      expect(readFileSync(csvPath, 'utf8')).toContain('alpha,2')
      const unapprovedCsvPath = join(dir, 'unapproved.csv')
      await expect(
        core.invoke(
          'workbook:export-csv',
          {
            sessionId: activeSessionId,
            fileName: 'source.csv',
            content: 'name,value\nalpha,3\n',
            hasFormulas: false,
            targetPath: unapprovedCsvPath,
          },
          context,
        ),
      ).rejects.toThrow(/approved by a save dialog/)

      const approvedCsvPath = join(dir, 'exported.csv')
      const selectedContext = {
        ...context,
        dialog: {
          showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
          showSaveDialog: async () => ({ canceled: false, filePath: approvedCsvPath }),
          showMessageBox: async () => ({ response: 1 }),
        },
      }
      const saveAs = (await core.invoke(
        'workbook:save',
        {
          sessionId: activeSessionId,
          mode: 'save-as',
          edits: [],
          structuralOps: [],
          sheetOps: [],
          sheetOrder: [],
        },
        selectedContext,
      )) as { canceled: boolean; csvSaveAsPath: string }
      expect(saveAs.csvSaveAsPath).toBe(approvedCsvPath)
      await core.invoke(
        'workbook:export-csv',
        {
          sessionId: activeSessionId,
          fileName: 'source.csv',
          content: 'name,value\nalpha,3\n',
          hasFormulas: false,
          targetPath: saveAs.csvSaveAsPath,
        },
        context,
      )
      expect(readFileSync(approvedCsvPath, 'utf8')).toContain('alpha,3')
      await core.invoke('workbook:close', activeSessionId, context)
    } finally {
      await runtime.close()
    }
  })

  it('uses the desktop recovery key and restores the recovery copy into the original workbook', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-recovery-'))
    tempDirs.push(dir)
    const repoRoot = resolve(process.cwd(), '..', '..')
    const sidecar = join(
      repoRoot,
      'apps',
      'sheets',
      'native',
      'xlsx-engine',
      'target',
      'release',
      process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar',
    )
    if (!existsSync(sidecar)) return

    const workbookPath = join(dir, 'empty.xlsx')
    writeFileSync(workbookPath, Buffer.alloc(0))
    const recoveryPath = join(
      dir,
      'sheets-autosave',
      `${createHash('sha1').update(workbookPath).digest('hex').slice(0, 16)}.xlsx`,
    )
    const library = createLibraryStore({
      recentPath: join(dir, 'recent.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'settings.json'),
    })
    const core = createBackendCore()
    const runtime = registerEditorRuntimeServices(core, {
      library,
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: sidecar,
      language: () => 'en',
    })
    const openContext = {
      transport: 'web' as const,
      senderId: 7332,
      meta: { url: `/sheets/?path=${encodeURIComponent(workbookPath)}` },
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showSaveDialog: async () => ({ canceled: true }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }
    const saveRequest = (sessionId: string) => ({
      sessionId,
      mode: 'save' as const,
      edits: [],
      bulkConstantFills: [],
      structuralOps: [],
      sheetOps: [],
      sheetOrder: [],
      filterStates: [],
      hyperlinkEdits: [],
      cfStates: [],
      dvStates: [],
      pageSetupStates: [],
      noteStates: [],
      formulaValues: [],
      tableAdditions: [],
      tableEdits: [],
      pivotAdditions: [],
      chartEdits: [],
      visualEdits: [],
      visualAdditions: [],
      cellImageAdditions: [],
      cellImageRemovals: [],
      sparklineAdditions: [],
      pivotCacheRefreshPaths: [],
      pivotRefreshUpdates: [],
      sheetProtections: [],
      protectedRangeStates: [],
      redactionStates: null,
      slicerState: null,
      definedNamesState: null,
      themeState: null,
      workbookProtectionState: null,
      externalLinkOps: null,
    })

    try {
      const firstOpen = (await core.invoke('workbook:select', undefined, openContext)) as {
        sessionId: string
      }
      const recoveryResult = (await core.invoke(
        'workbook:write-recovery',
        saveRequest(firstOpen.sessionId),
        openContext,
      )) as { ok: boolean }
      expect(recoveryResult.ok).toBe(true)
      expect(existsSync(recoveryPath)).toBe(true)
      expect(readFileSync(workbookPath)).toHaveLength(0)
      await core.invoke('workbook:close', firstOpen.sessionId, openContext)

      const restored = (await core.invoke('workbook:select', undefined, {
        ...openContext,
        senderId: 7333,
      })) as { sessionId: string; path: string; restoredFromRecovery: boolean }
      expect(restored.path).toBe(workbookPath)
      expect(restored.restoredFromRecovery).toBe(true)

      await core.invoke('workbook:save', saveRequest(restored.sessionId), {
        ...openContext,
        senderId: 7333,
      })
      expect(readFileSync(workbookPath).byteLength).toBeGreaterThan(0)
      expect(existsSync(recoveryPath)).toBe(false)
    } finally {
      await runtime.close()
    }
  })

  it('reserves concurrent draft names, retargets recovery, then tracks Save As and shell moves', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-rename-'))
    tempDirs.push(dir)
    const repoRoot = resolve(process.cwd(), '..', '..')
    const sidecar = join(
      repoRoot,
      'apps',
      'sheets',
      'native',
      'xlsx-engine',
      'target',
      'release',
      process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar',
    )
    if (!existsSync(sidecar)) return

    const library = createLibraryStore({
      recentPath: join(dir, 'recent.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'settings.json'),
    })
    const core = createBackendCore()
    const runtime = registerEditorRuntimeServices(core, {
      library,
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: sidecar,
      language: () => 'en',
    })
    const context = {
      transport: 'web' as const,
      senderId: 7334,
      meta: { url: '/sheets/?new=1' },
      dialog: {
        showOpenDialog: async () => ({canceled:true,filePaths:[]}),
        showMessageBox: async () => ({response:0}),
        showSaveDialog: async ({defaultPath}:{defaultPath?: string}) => ({ canceled:false, filePath:defaultPath! }),
      },
    }

    try {
      const other = {...context, senderId:7335}
      expect(await core.invoke('sheets:has-queued-workbook', undefined,context)).toBe(true)
      const [opened, second] = await Promise.all([context,other].map(async ctx=>{
        const file = await core.invoke('workbook:select', undefined,ctx) as {sessionId:string; path:string; name:string}
        expect(file).toMatchObject({needsSaveAs:true,unsavedNew:true})
        expect(await core.invoke('sheets:has-queued-workbook',undefined,ctx)).toBe(false)
        return file
      })) as [{sessionId:string;path:string;name:string},{sessionId:string;path:string;name:string}]
      expect(opened.name).not.toBe(second.name)
      const workbookPath=opened.path
      const save = (sessionId:string)=>({sessionId,mode:'save',edits:[],structuralOps:[],sheetOps:[],sheetOrder:[]})
      await Promise.all([core.invoke('workbook:write-recovery',save(opened.sessionId),context),core.invoke('workbook:write-recovery',save(second.sessionId),other)])
      expect(runtime.sheets.drafts.pendingRecoveries()).toHaveLength(2)
      const renameResult = (await core.invoke(
        'workbook:auto-rename',
        [opened.sessionId, 'Quarterly Review'],
        context,
      )) as { renamed: boolean; name?: string }
      const renamedPath = join(dir, 'Quarterly Review.xlsx')
      expect(renameResult).toEqual({ renamed: true, name: 'Quarterly Review.xlsx' })
      expect(existsSync(renamedPath)).toBe(false)
      expect(runtime.sheets.drafts.pendingRecoveries()).toContain(renamedPath)
      await core.invoke('workbook:close',second.sessionId,other)
      expect(runtime.sheets.drafts.pendingRecoveries()).toEqual([renamedPath])
      expect(existsSync(second.path)).toBe(false)
      const {file} = await core.invoke('workbook:save',save(opened.sessionId),context) as {file:{sessionId:string}}
      expect(file).toMatchObject({path:renamedPath,needsSaveAs:false})
      expect(runtime.sheets.drafts.pendingRecoveries()).toEqual([])
      expect(existsSync(workbookPath)).toBe(false)
      expect(existsSync(renamedPath)).toBe(true)

      const movedPath=join(dir,'Moved.xlsx')
      renameSync(renamedPath,movedPath)
      expect(await runtime.sheets.renameWorkbook({...context,senderId:7335},renamedPath,movedPath)).toBe(false)
      expect(await runtime.sheets.renameWorkbook(context,renamedPath,movedPath)).toBe(true)
      expect(runtime.sheets.resolvePath(context,file.sessionId)).toBe(movedPath)
      const saved=await core.invoke('workbook:save',{sessionId:file.sessionId,mode:'save',edits:[],structuralOps:[],sheetOps:[],sheetOrder:[]},context) as {file:{sessionId:string}}
      expect(saved).toMatchObject({canceled:false,file:{path:movedPath}})
      expect(existsSync(renamedPath)).toBe(false)
      expect(readFileSync(movedPath).byteLength).toBeGreaterThan(0)
      await core.invoke('workbook:close', saved.file.sessionId, context)
    } finally {
      await runtime.close()
    }
  })
})
