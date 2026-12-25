import { existsSync } from 'node:fs'
import { link, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { afterEach, beforeEach, expect, it } from 'vitest'
import type { ApiContext } from '@genoffice/api-contract'
import { BackendCore } from '../src/core'
import { blankPdfBuffer, createBlankPdfFile } from '../src/pdf/blank-pdf'
import { registerPdfRuntimeService } from '../src/pdf/runtime-service'
import { DEFAULT_PRINT_LAYOUT } from '../src/pdf/shared/print-layout'

let directory: string
let source: string
let target: string

beforeEach(async () => {
  directory = await mkdtemp(join(tmpdir(), 'pdf-runtime-'))
  source = join(directory, 'source.pdf')
  target = join(directory, 'copy.pdf')
  await writeFile(source, await blankPdfBuffer())
})

afterEach(async () => {
  await rm(directory, { recursive: true, force: true })
})

function setup(
  options: {
    officeConverter?: Parameters<typeof registerPdfRuntimeService>[1]['officeConverter']
    officeHost?: Parameters<typeof registerPdfRuntimeService>[1]['officeHost']
    locale?: () => string
    platform?: string
    defaultPrinterName?: () => Promise<string | undefined>
    queryPaperSizes?: Parameters<typeof registerPdfRuntimeService>[1]['queryPaperSizes']
  } = {},
) {
  const core = new BackendCore()
  const service = registerPdfRuntimeService(core, {
    userDataDir: directory,
    defaultSaveDir: () => directory,
    authorName: () => 'Test Author',
    defaultZoom: () => 'page',
    officeConverter: options.officeConverter,
    officeHost:options.officeHost,
    locale: options.locale,
    platform: options.platform,
    defaultPrinterName: options.defaultPrinterName,
    queryPaperSizes: options.queryPaperSizes,
  })
  const events: Array<[string, unknown]> = []
  const context: ApiContext = {
    transport: 'web',
    senderId: 10,
    meta: { url: '/pdf/?path=' + encodeURIComponent(source) },
    emit: (channel, payload) => {
      events.push([channel, payload])
    },
    dialog: {
      showSaveDialog: async () => ({ canceled: false, filePath: target }),
      showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
      showMessageBox: async () => ({ response: 0 }),
    },
  }
  const saveRequest = { path: source, markups: [], drawings: [], stamps: [], formValues: [] }
  return { core, service, context, events, saveRequest }
}

it.each(['electron', 'web'] as const)(
  'merges the active PDF with one dialog pick via %s',
  async (transport) => {
    const { core, service, context } = setup()
    context.transport = transport
    if(transport==='electron')service.track(context,source)
    const attachment = join(directory, 'attachment.pdf')
    const document = await PDFDocument.create()
    document.addPage([333, 444])
    await writeFile(attachment, await document.save())
    context.dialog!.showOpenDialog = async () => ({ canceled: false, filePaths: [attachment] })
    const opened: string[] = []
    context.openFile = async (path) => {
      opened.push(path)
      return true
    }
    const result = (await core.invoke(
      'pdf:merge-pdf',
      { path: source, suggestedName: 'merged.pdf' },
      context,
    )) as {
      ok: boolean
      savedPath: string
      appendedCount: number
    }
    expect(result).toMatchObject({ ok: true, appendedCount: 1 })
    expect(result.savedPath).toBe(join(directory, 'merged.pdf'))
    expect(opened).toEqual([result.savedPath])
    const merged = await PDFDocument.load(await readFile(result.savedPath))
    expect(merged.getPageCount()).toBe(2)
    expect(merged.getPage(1).getSize()).toEqual({ width: 333, height: 444 })
    await expect(core.invoke('pdf:read-file', attachment, context)).rejects.toMatchObject({
      code: 'permission-denied',
    })
  },
)

it('rejects an ungranted merge source before opening a picker', async () => {
  const { core, context } = setup()
  let opened = false
  context.dialog!.showOpenDialog = async () => {
    opened = true
    return { canceled: true, filePaths: [] }
  }
  await expect(core.invoke('pdf:merge-pdf', { path: target }, context)).rejects.toMatchObject({
    code: 'permission-denied',
  })
  expect(opened).toBe(false)
})

it('returns the renderer cancellation result without creating a merged file', async () => {
  const { core, context } = setup()
  await expect(core.invoke('pdf:merge-pdf', { path: source }, context)).resolves.toEqual({
    ok: true,
    canceled: true,
  })
  expect(existsSync(join(directory, 'Merged.pdf'))).toBe(false)
})

it('shares locale paper defaults and delegates only a concrete macOS queue to the host', async () => {
  const queryPaperSizes = async (queue: string) => ({
    sizes: [{ name: queue, label: 'Custom', width: 500, height: 700 }],
  })
  const { core, context } = setup({
    locale: () => 'en-US',
    platform: 'darwin',
    defaultPrinterName: async () => 'Office_Printer',
    queryPaperSizes,
  })

  await expect(core.invoke('pdf:paper-sizes', '*', context)).resolves.toMatchObject({
    defaultName: 'Letter',
    sizes: expect.arrayContaining([expect.objectContaining({ name: 'A4' })]),
  })
  await expect(core.invoke('pdf:paper-sizes', '', context)).resolves.toEqual({
    sizes: [{ name: 'Office_Printer', label: 'Custom', width: 500, height: 700 }],
    defaultName: 'Letter',
  })
  await expect(core.invoke('pdf:paper-sizes', 'Named_Queue', context)).resolves.toMatchObject({
    sizes: [expect.objectContaining({ name: 'Named_Queue' })],
    defaultName: 'Letter',
  })
})

it('uses shared standard paper defaults when a platform queue is unavailable', async () => {
  const { core, context } = setup({ locale: () => 'en-GB', platform: 'win32' })
  await expect(core.invoke('pdf:paper-sizes', 'Printer', context)).resolves.toMatchObject({
    defaultName: 'A4',
    sizes: expect.arrayContaining([expect.objectContaining({ name: 'Letter' })]),
  })
})

it('does not authorize an Electron conversion from the renderer URL alone', async()=>{
 const {core,context}=setup()
 context.transport='electron'
 await expect(core.invoke('pdf:convert-office','docx',context)).rejects.toMatchObject({code:'permission-denied'})
})

it.each(['convert','cancel','close'] as const)('preserves the selected destination across native password retries: %s',async(action)=>{
 const log:string[]=[]
 const path=join(directory,'report.md')
 await writeFile(path,'previous file')
 const {core,service,context}=setup({
  officeHost:()=>({
   flush:async()=>{log.push('flush');return true},
   pick:async()=>{log.push('pick');return {canceled:false,filePath:path.slice(0,-3)}},
   prepareTarget:async target=>{expect(target).toBe(path);return true},
   progress:page=>log.push('page '+page),
   password:async retry=>{log.push(retry?'retry':'ask');if(!retry)return 'incorrect';if(action==='close')service.forget(context);return action==='cancel'?null:'correct'},
   completed:async(target,notice)=>{expect(target).toBe(path);expect(notice.ocr).toEqual([1]);log.push('opened')},
   failure:message=>{throw Error(message)},finish:()=>log.push('done'),
  }),
  officeConverter:async(_bytes,format,password,options)=>{
    if(password!=='correct')return {ok:false,errorCode:'password-required',error:'protected'}
    options?.onProgress?.(1,1)
    return {ok:true,format,bytes:Buffer.from('converted'),pageResults:[{page:1,status:'ocr'}],warnings:[],scannedDocument:false,pages:1}
  },
 })
 context.transport='electron'
 service.track(context,source)
 const converted=action==='convert'
 await expect(core.invoke('pdf:convert-office','md',context)).resolves.toMatchObject(converted?{ok:true,path}:{ok:false,canceled:true})
 expect(log).toEqual(['flush','pick','ask','retry',...(converted?['page 1','opened']:[]),'done'])
 expect(await readFile(path,'utf8')).toBe(converted?'converted':'previous file')
})

it.each(['docx', 'pptx', 'xlsx', 'md', 'html'] as const)(
  'converts an authorized PDF to %s bytes, writes the selected output, and opens it',
  async (format) => {
    const outputPath = join(directory, `converted.${format}`)
    const output = Buffer.from(`${format} bytes`)
    const opened: string[] = []
    const requestedFormats: string[] = []
    const { core, context } = setup({
      officeConverter: async (_bytes, requestedFormat) => {
        requestedFormats.push(requestedFormat)
        return {
          ok: true,
          format: requestedFormat,
          bytes: output,
          pages: 1,
          warnings: [],
          pageResults: [],
          scannedDocument: false,
        }
      },
    })
    context.dialog!.showSaveDialog = async () => ({ canceled: false, filePath: outputPath })
    context.openFile = async (path) => {
      opened.push(path)
      return true
    }
    await core.invoke('pdf:consume-pending', undefined, context)

    await expect(core.invoke('pdf:convert-office', format, context)).resolves.toMatchObject({
      ok: true,
      path: outputPath,
      format,
    })
    expect(await readFile(outputPath)).toEqual(output)
    expect(opened).toEqual([outputPath])
    expect(requestedFormats).toEqual([format])
  },
)

it('uses the same authorized page selection for native print, saved PDFs and temporary sheets', async () => {
  const { core, service, context } = setup()
  const document = await PDFDocument.create()
  document.addPage([320, 480])
  document.addPage([420, 580])
  await writeFile(source, await document.save({ useObjectStreams: false }))
  await core.invoke('pdf:consume-pending', undefined, context)
  const desktop = { transport: 'electron' as const, senderId: context.senderId }
  service.track(desktop, source)
  const request = { path: source, pages: [2], layout: DEFAULT_PRINT_LAYOUT }
  const native = await PDFDocument.load(await service.imposePrintBytes(desktop, request))
  expect(native.getPages().map((page) => page.getSize())).toEqual([{ width: 420, height: 580 }])

  const invalid = { ...request, pages: [] }
  await expect(service.imposePrintBytes(desktop, invalid)).rejects.toThrow('Invalid page selection')
  await expect(core.invoke('pdf:impose-print', invalid, context)).resolves.toMatchObject({ ok: false })
  await expect(core.invoke('pdf:save-imposed-pdf', invalid, context)).resolves.toMatchObject({ ok: false })
  const ungranted = { ...request, path: target }
  await expect(service.imposePrintBytes(desktop, ungranted)).rejects.toThrow('path not granted')
  await expect(core.invoke('pdf:impose-print', ungranted, context)).resolves.toMatchObject({ ok: false })

  const imposedResult: unknown = await core.invoke(
    'pdf:impose-print',
    request,
    context,
  )
  const imposed = imposedResult as { ok: boolean; path: string; error?: string }
  expect(imposed.ok).toBe(true)
  if (!imposed.ok) return
  expect(existsSync(imposed.path)).toBe(true)
  const imposedPdf = await PDFDocument.load(await readFile(imposed.path))
  expect(imposedPdf.getPages().map((page) => page.getSize())).toEqual([{ width: 420, height: 580 }])
  const saved = (await core.invoke('pdf:save-imposed-pdf', request, context)) as {
    ok: boolean
    savedPath: string
  }
  expect(saved.ok).toBe(true)
  const savedPdf = await PDFDocument.load(await readFile(saved.savedPath))
  expect(savedPdf.getPages().map((page) => page.getSize())).toEqual([{ width: 420, height: 580 }])
  await expect(
    core.invoke('pdf:read-file-chunk', [imposed.path, 0, 5], context),
  ).resolves.toMatchObject({
    fileSize: expect.any(Number),
  })

  await core.invoke('pdf:release-print-sheets', imposed.path, context)
  expect(existsSync(imposed.path)).toBe(false)
  await expect(core.invoke('pdf:read-file-chunk', [imposed.path, 0, 5], context)).rejects.toThrow()
})

it('rejects coerced PDF chunk offsets and keeps file grants isolated per renderer', async () => {
  const { core, context } = setup()
  await core.invoke('pdf:consume-pending', undefined, context)
  const firstChunk = (await core.invoke('pdf:read-file-chunk', [source, 0, 5], context)) as {
    data: Uint8Array
    fileSize: number
  }
  expect(firstChunk.data).toEqual(new Uint8Array((await readFile(source)).subarray(0, 5)))
  expect(firstChunk.fileSize).toBe((await readFile(source)).byteLength)

  await expect(core.invoke('pdf:read-file-chunk', [source, '0', 5], context)).rejects.toMatchObject(
    { code: 'invalid-argument' },
  )
  await expect(
    core.invoke('pdf:read-file-chunk', [source, 0, null], context),
  ).rejects.toMatchObject({ code: 'invalid-argument' })

  const otherContext: ApiContext = {
    ...context,
    senderId: 11,
    meta: { url: '/pdf/' },
  }
  await expect(
    core.invoke('pdf:read-file-chunk', [source, 0, 5], otherContext),
  ).rejects.toMatchObject({ code: 'permission-denied' })
})

it('uses the shared file scan for XFA markers and requires a renderer path grant', async () => {
  const { core, context } = setup()
  await writeFile(source, '%PDF-1.7\n/AcroForm << /XFA [1 0 R] >>')
  await core.invoke('pdf:consume-pending', undefined, context)
  await expect(core.invoke('pdf:file-has-xfa-marker', source, context)).resolves.toBe(true)

  const otherContext: ApiContext = {
    ...context,
    senderId: 12,
    meta: { url: '/pdf/' },
  }
  await expect(core.invoke('pdf:file-has-xfa-marker', source, otherContext)).rejects.toMatchObject({
    code: 'permission-denied',
  })
})

it('rejects PDF Office conversion paths outside the current renderer grant', async () => {
  let converted = false
  const { core, context } = setup({
    officeConverter: async () => {
      converted = true
      return { ok: false, error: 'unused', errorCode: 'conversion-failed' }
    },
  })
  const otherPdf = join(directory, 'other.pdf')
  await writeFile(otherPdf, await blankPdfBuffer())
  await expect(
    core.invoke(
      'pdf:convert-office-bytes',
      {
        path: otherPdf,
        format: 'docx',
      },
      context,
    ),
  ).rejects.toMatchObject({ code: 'permission-denied' })
  expect(converted).toBe(false)
})

it('keeps a selected output path across encrypted PDF password retries', async () => {
  const outputPath = join(directory, 'protected.docx')
  const passwords: Array<string | undefined> = []
  const opened: string[] = []
  const { core, context } = setup({
    officeConverter: async (_bytes, format, password) => {
      passwords.push(password)
      if (!password) {
        return { ok: false, error: 'Password required.', errorCode: 'password-required' }
      }
      return {
        ok: true,
        format,
        bytes: Buffer.from('protected docx bytes'),
        pages: 1,
        warnings: [],
        pageResults: [],
        scannedDocument: false,
      }
    },
  })
  let pickCount = 0
  context.dialog!.showSaveDialog = async () => {
    pickCount++
    return { canceled: false, filePath: outputPath }
  }
  context.openFile = async (path) => {
    opened.push(path)
    return true
  }
  await core.invoke('pdf:consume-pending', undefined, context)

  const first = (await core.invoke('pdf:convert-office', 'docx', context)) as {
    ok: boolean
    targetPath: string
  }
  expect(first).toMatchObject({ ok: false, errorCode: 'password-required', targetPath: outputPath })
  await expect(
    core.invoke(
      'pdf:convert-office',
      {
        format: 'docx',
        password: 'secret',
        targetPath: first.targetPath,
      },
      context,
    ),
  ).resolves.toMatchObject({ ok: true, path: outputPath })

  expect(pickCount).toBe(1)
  expect(passwords).toEqual([undefined, 'secret'])
  expect(opened).toEqual([outputPath])
})

it('cancels an in-flight Office conversion and blocks duplicate conversion writes', async () => {
  const outputPath = join(directory, 'cancelled.docx')
  let started!: () => void
  const conversionStarted = new Promise<void>((resolve) => {
    started = resolve
  })
  let resolveConversion!: (result: {
    ok: true
    format: 'docx'
    bytes: Uint8Array
    pages: number
    warnings: string[]
    pageResults: unknown[]
    scannedDocument: boolean
  }) => void
  const { core, context } = setup({
    officeConverter: () =>
      new Promise((resolve) => {
        resolveConversion = resolve
        started()
      }),
  })
  context.dialog!.showSaveDialog = async () => ({ canceled: false, filePath: outputPath })
  await core.invoke('pdf:consume-pending', undefined, context)

  const running = core.invoke('pdf:convert-office', 'docx', context)
  await conversionStarted
  await expect(
    core.invoke(
      'pdf:convert-office',
      {
        format: 'docx',
        targetPath: outputPath,
      },
      context,
    ),
  ).resolves.toMatchObject({ ok: false })
  await core.invoke('pdf:cancel-office-conversion', outputPath, context)
  resolveConversion({
    ok: true,
    format: 'docx',
    bytes: Buffer.from('must not land'),
    pages: 1,
    warnings: [],
    pageResults: [],
    scannedDocument: false,
  })
  await expect(running).resolves.toMatchObject({ ok: false, canceled: true })
  await expect(readFile(outputPath)).rejects.toThrow()
})

it('saves an edited copy and continues reading and editing the original document', async () => {
  const { core, service, context, events, saveRequest } = setup()
  const original = await readFile(source)
  await core.invoke('pdf:dirty-changed', true, context)
  let copied: unknown
  let resolveWrite!: () => void
  let rejectWrite!: (error: unknown) => void
  const pendingWrite = new Promise<void>((resolve, reject) => {
    resolveWrite = resolve
    rejectWrite = reject
  })
  context.emit = (channel, payload) => {
    events.push([channel, payload])
    if (channel === 'pdf:save-as-request') {
      void (async () => {
        copied = await core.invoke(
          'pdf:save',
          { ...saveRequest, targetPath: payload, metadata: { title: 'Edited copy' } },
          context,
        )
        await core.invoke('pdf:save-as-result', true, context)
      })().then(resolveWrite, rejectWrite)
    }
  }
  await expect(core.invoke('pdf:request-save-as', source, context)).resolves.toBe(true)
  await pendingWrite
  expect(copied).toMatchObject({ ok: true })
  expect(await readFile(source)).toEqual(original)
  expect((await PDFDocument.load(await readFile(target))).getTitle()).toBe('Edited copy')
  expect(await core.invoke('pdf:consume-pending', undefined, context)).toBe(source)
  expect(service.isDirty(context)).toBe(true)
  await expect(core.invoke('pdf:save', saveRequest, context)).resolves.toMatchObject({ ok: true })
  expect(service.isDirty(context)).toBe(false)
  expect(events[0]).toEqual(['pdf:save-as-flow', true])
  expect(events.at(-1)).toEqual(['pdf:save-as-flow', false])
})

it('atomically auto-renames a new PDF, skips collisions, and revokes the old grant', async () => {
  const { core, context } = setup()
  context.meta = { url: '/pdf/?new=1' }
  const oldPath = (await core.invoke('pdf:consume-pending', undefined, context)) as string
  expect(oldPath).toBeTruthy()
  const occupied = join(dirname(oldPath), 'Quarterly Report.pdf')
  await writeFile(occupied, 'occupied')

  const renamed = await core.invoke('pdf:auto-rename', [oldPath, 'Quarterly Report'], context)
  expect(renamed).toMatchObject({
    renamed: true,
    path: join(dirname(oldPath), 'Quarterly Report-2.pdf'),
  })
  await expect(core.invoke('pdf:read-file', oldPath, context)).rejects.toMatchObject({
    code: 'permission-denied',
  })
  const nextPath = (renamed as { path: string }).path
  expect(
    ((await core.invoke('pdf:read-file', nextPath, context)) as Uint8Array).byteLength,
  ).toBeGreaterThan(0)
  expect(await readFile(occupied, 'utf8')).toBe('occupied')
  expect(existsSync(oldPath)).toBe(false)
  expect(await core.invoke('pdf:consume-pending', undefined, context)).toBe(nextPath)
  expect(await core.invoke('pdf:is-untitled', nextPath, context)).toBe(false)
  await writeFile(oldPath, 'recreated')
  await expect(core.invoke('pdf:read-file', oldPath, context)).rejects.toMatchObject({
    code: 'permission-denied',
  })
})

it('cancels a picker without writing either file or requesting a renderer save', async () => {
  const { core, context, events } = setup()
  context.dialog!.showSaveDialog = async () => ({ canceled: true })
  const original = await readFile(source)
  await expect(core.invoke('pdf:request-save-as', source, context)).resolves.toBe(false)
  expect(events).toEqual([
    ['pdf:save-as-flow', true],
    ['pdf:save-as-flow', false],
  ])
  expect(await readFile(source)).toEqual(original)
  expect(existsSync(target)).toBe(false)
})

it('keeps one save-as waiter per renderer and releases it when the connection closes', async () => {
  const { core, service, context, events } = setup()
  const controller = new AbortController()
  context.signal = controller.signal
  let resolveRequested!: () => void
  const requested = new Promise<void>((resolve) => {
    resolveRequested = resolve
  })
  context.emit = (channel, value) => {
    events.push([channel, value])
    if (channel === 'pdf:save-as-request') resolveRequested()
  }
  const first = core.invoke('pdf:request-save-as', source, context)
  await requested
  await expect(core.invoke('pdf:request-save-as', source, context)).resolves.toBe(false)
  controller.abort()
  await expect(first).resolves.toBe(false)
  expect(service.isDirty(context)).toBe(false)
  expect(events.at(-1)).toEqual(['pdf:save-as-flow', false])
})

it('rejects direct target writes and redaction copies that alias the source file', async () => {
  const { core, context, events, saveRequest } = setup()
  const original = await readFile(source)
  await expect(
    core.invoke('pdf:save', { ...saveRequest, targetPath: target }, context),
  ).resolves.toMatchObject({ ok: false })
  await link(source, target)
  await expect(core.invoke('pdf:request-redaction-copy', source, context)).resolves.toBe(false)
  expect(events.some(([channel]) => channel === 'pdf:save-as-request')).toBe(false)
  await expect(
    core.invoke(
      'pdf:save',
      { ...saveRequest, redactions: [{ pageIndex: 0, rect: [0, 0, 100, 100] }] },
      context,
    ),
  ).resolves.toMatchObject({ ok: false })
  expect(await readFile(source)).toEqual(original)
})

it('shares an initialized new-document session across simultaneous calls', async () => {
  const { core, context } = setup()
  context.meta = { url: '/pdf/?new=1' }
  const [first, second] = await Promise.all([
    core.invoke('pdf:consume-pending', undefined, context),
    core.invoke('pdf:consume-pending', undefined, context),
  ])
  expect(first).toEqual(second)
  expect(typeof first).toBe('string')
  expect((await PDFDocument.load(await readFile(first as string))).getPageCount()).toBe(1)
})

it('creates concurrent blank PDFs at distinct paths without overwriting either document', async () => {
  const [first, second] = await Promise.all([
    createBlankPdfFile(directory, 'untitled.pdf'),
    createBlankPdfFile(directory, 'untitled.pdf'),
  ])
  expect(first).not.toBe(second)
  for (const path of [first, second]) {
    const document = await PDFDocument.load(await readFile(path))
    expect(document.getPageCount()).toBe(1)
  }
})
