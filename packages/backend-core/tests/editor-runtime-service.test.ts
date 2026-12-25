import { createHash } from 'node:crypto'
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { API_METHODS, type ApiFileDialogOptions } from '@genoffice/api-contract'
import { buildDocx, IMAGE_PARAGRAPH_XML } from '../../docx-engine/tests/helpers/build-docx'
import { OFFICE_THEME_XML } from '../../docx-engine/tests/helpers/themed-docx'
import { createBackendCore, createLibraryStore, registerEditorRuntimeServices } from '../src/index'
import {
  currentDocPasswordIntentRevision,
  docPasswordFor,
  decryptDocx,
  decryptRecoveryCopy,
  encryptDocx,
  isEncryptedDocx,
  markDiskEncrypted,
  rememberDocPassword,
  setDocPassword,
  snapshotDocPassword,
} from '../src/docx-encryption'
import { readLazyMedia } from '../src/docx-lazy-media'

let dir: string
const runtimes: ReturnType<typeof registerEditorRuntimeServices>[] = []

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'editor-runtime-'))
})

afterEach(async () => {
  await Promise.all(runtimes.splice(0).map(runtime => runtime.close()))
  rmSync(dir, { recursive: true, force: true })
})

function createRuntime(
  options: {
    createDocument?: Parameters<typeof registerEditorRuntimeServices>[1]['createDocument']
    openLinkSource?: Parameters<typeof registerEditorRuntimeServices>[1]['openLinkSource']
    isTrustedSheetsRenderer?: (senderId: number) => boolean
    consumeDocsNewBlank?: (senderId: number) => boolean
    consumeDocsAiContent?: (senderId: number) => unknown
    consumeDocsHeadlessExport?: (senderId: number) => unknown
    canDocsWritePath?: (senderId: number, filePath: string) => boolean
    canDocsSaveToPath?: Parameters<typeof registerEditorRuntimeServices>[1]['canDocsSaveToPath']
    isDocsRendererTornDown?: (senderId: number) => boolean
    detachedWindowCount?: () => number
    systemLocale?: () => string
    consumeSheetsNewBlank?: () => boolean
    hasQueuedWorkbook?: (senderId: number) => boolean
    consumeSheetsHeadlessExport?: (senderId: number) => string | null
    isSheetsHeadlessExport?: () => boolean
    numberLocale?: () => string
    consumeSlidesHeadlessExport?: (senderId: number) => string | null
    slidesClipboardProbe?: () => boolean
    slidesImageCodec?: Parameters<typeof registerEditorRuntimeServices>[1]['slidesImageCodec']
    slidesImageThumbnail?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['slidesImageThumbnail']
    slidesPdfWindow?: Parameters<typeof registerEditorRuntimeServices>[1]['slidesPdfWindow']
    canExportSlidesPdfPath?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['canExportSlidesPdfPath']
    onSlidesPdfExported?: Parameters<typeof registerEditorRuntimeServices>[1]['onSlidesPdfExported']
    onDocsOpened?: Parameters<typeof registerEditorRuntimeServices>[1]['onDocsOpened']
    onDocsSaved?: Parameters<typeof registerEditorRuntimeServices>[1]['onDocsSaved']
    docsSaveAsDialogOptions?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['docsSaveAsDialogOptions']
    docsSaveAsExportFormat?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['docsSaveAsExportFormat']
    docsSaveImageDialog?: Parameters<typeof registerEditorRuntimeServices>[1]['docsSaveImageDialog']
    onDocsExportSelected?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['onDocsExportSelected']
    getSlidesSession?: Parameters<typeof registerEditorRuntimeServices>[1]['getSlidesSession']
    onSlidesSessionOpened?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['onSlidesSessionOpened']
    onSlidesSessionChanged?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['onSlidesSessionChanged']
    onSlidesHistoryChanged?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['onSlidesHistoryChanged']
    slidesUntitledSavePath?: Parameters<
      typeof registerEditorRuntimeServices
    >[1]['slidesUntitledSavePath']
    slidesSaveAsPath?: Parameters<typeof registerEditorRuntimeServices>[1]['slidesSaveAsPath']
    onSlidesSaved?: Parameters<typeof registerEditorRuntimeServices>[1]['onSlidesSaved']
    canOpenSlidesPath?: Parameters<typeof registerEditorRuntimeServices>[1]['canOpenSlidesPath']
    prepareSlidesPath?: Parameters<typeof registerEditorRuntimeServices>[1]['prepareSlidesPath']
    readSlidesOpenFile?: Parameters<typeof registerEditorRuntimeServices>[1]['readSlidesOpenFile']
    pickSlidesOpenPath?: Parameters<typeof registerEditorRuntimeServices>[1]['pickSlidesOpenPath']
  } = {},
) {
  const settingsPath = join(dir, 'app-settings.json')
  const library = createLibraryStore({
    recentPath: join(dir, 'recent.json'),
    starredPath: join(dir, 'starred.json'),
    settingsPath,
  })
  const core = createBackendCore()
  const runtime = registerEditorRuntimeServices(core, {
    library,
    userDataDir: dir,
    defaultSaveDir: () => join(dir, 'documents'),
    authorName: () => 'Test Author',
    createDocument: options.createDocument,
    openLinkSource: options.openLinkSource,
    uniquePath: (folder, name) => join(folder, name),
    isTrustedSheetsRenderer: options.isTrustedSheetsRenderer,
    canDocsWritePath: options.canDocsWritePath,
    canDocsSaveToPath: options.canDocsSaveToPath,
    isDocsRendererTornDown: options.isDocsRendererTornDown,
    sidecarPath: join(dir, 'xlsx-sidecar'),
    language: () => 'en',
    numberLocale: options.numberLocale,
    consumeDocsNewBlank: options.consumeDocsNewBlank,
    consumeDocsAiContent: options.consumeDocsAiContent,
    consumeDocsHeadlessExport: options.consumeDocsHeadlessExport,
    detachedWindowCount: options.detachedWindowCount,
    systemLocale: options.systemLocale,
    consumeSheetsNewBlank: options.consumeSheetsNewBlank,
    hasQueuedWorkbook: options.hasQueuedWorkbook,
    consumeSheetsHeadlessExport: options.consumeSheetsHeadlessExport,
    isSheetsHeadlessExport: options.isSheetsHeadlessExport,
    consumeSlidesHeadlessExport: options.consumeSlidesHeadlessExport,
    slidesClipboardProbe: options.slidesClipboardProbe,
    slidesImageCodec: options.slidesImageCodec,
    slidesImageThumbnail: options.slidesImageThumbnail,
    slidesPdfWindow: options.slidesPdfWindow,
    canExportSlidesPdfPath: options.canExportSlidesPdfPath,
    onSlidesPdfExported: options.onSlidesPdfExported,
    onDocsOpened: options.onDocsOpened,
    onDocsSaved: options.onDocsSaved,
    docsSaveAsDialogOptions: options.docsSaveAsDialogOptions,
    docsSaveAsExportFormat: options.docsSaveAsExportFormat,
    docsSaveImageDialog: options.docsSaveImageDialog,
    onDocsExportSelected: options.onDocsExportSelected,
    getSlidesSession: options.getSlidesSession,
    onSlidesSessionOpened: options.onSlidesSessionOpened,
    onSlidesSessionChanged: options.onSlidesSessionChanged,
    onSlidesHistoryChanged: options.onSlidesHistoryChanged,
    slidesUntitledSavePath: options.slidesUntitledSavePath,
    slidesSaveAsPath: options.slidesSaveAsPath,
    onSlidesSaved: options.onSlidesSaved,
    canOpenSlidesPath: options.canOpenSlidesPath,
    prepareSlidesPath: options.prepareSlidesPath,
    readSlidesOpenFile: options.readSlidesOpenFile,
    pickSlidesOpenPath: options.pickSlidesOpenPath,
  })
  runtimes.push(runtime)
  return { core, library, docsRuntime: runtime.docs, slides: runtime.slides }
}

describe('editor runtime service', () => {
  it('opens a converted Writer copy through the same Docs session while guarding desktop paths', async () => {
    const {core}=createRuntime()
    const path=join(dir,'writer.ott')
    const target=join(dir,'converted.docx')
    const zip=new JSZip()
    zip.file('content.xml','<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text><text:p>Imported writer text</text:p></office:text></office:body></office:document-content>')
    const original=await zip.generateAsync({type:'nodebuffer'})
    writeFileSync(path,original)
    const context={transport:'electron' as const,senderId:20,dialog:{
      showOpenDialog:async(options?:ApiFileDialogOptions)=>{
        expect(options?.filters?.[0]?.extensions).toEqual(['docx','odt','ott','doc','dot','hwpx','hwp'])
        return {canceled:false,filePaths:[path]}
      },
      showSaveDialog:async()=>({canceled:false,filePath:target}),
      showMessageBox:async()=>({response:0}),
    }}
    expect(await core.invoke('docs:open-path',path,context)).toBeNull()
    expect(existsSync(target)).toBe(false)
    expect(await core.invoke('docs:open',undefined,context)).toMatchObject({path:target,name:'converted.docx'})
    const result=await JSZip.loadAsync(readFileSync(target))
    expect(await result.file('word/document.xml')?.async('string')).toContain('Imported writer text')
    expect(readFileSync(path)).toEqual(original)
  })

  it('saves a validated Docs image through the shared service and selected host path', async () => {
    const target = join(dir, 'image.png')
    const { core } = createRuntime({
      docsSaveImageDialog: async (_context, fileName) => {
        expect(fileName).toBe('image.png')
        return target
      },
    })

    await expect(
      core.invoke(API_METHODS.docsSaveImageAs, 'data:image/png;base64,aGVsbG8=', {
        transport: 'web',
      }),
    ).resolves.toEqual({ ok: true, path: target })
    expect(readFileSync(target, 'utf8')).toBe('hello')
    await expect(
      core.invoke(API_METHODS.docsSaveImageAs, 'file:///etc/passwd', { transport: 'web' }),
    ).resolves.toMatchObject({ ok: false, error: 'unsupported image url' })
  })

  it('does not open a Docs image save dialog for an aborted renderer', async () => {
    let opened = false
    const { core } = createRuntime({
      docsSaveImageDialog: async () => {
        opened = true
        return join(dir, 'late.png')
      },
    })
    const controller = new AbortController()
    controller.abort()

    await expect(
      core.invoke(API_METHODS.docsSaveImageAs, 'data:image/png;base64,aGVsbG8=', {
        transport: 'web',
        signal: controller.signal,
      }),
    ).resolves.toEqual({ ok: false })
    expect(opened).toBe(false)
  })

  it('bounds Slides image thumbnail requests and rejects non-string targets', async () => {
    const decoded: Uint8Array[] = []
    const { core } = createRuntime({
      slidesImageThumbnail: async (bytes) => {
        decoded.push(bytes)
        return { base64: 'thumb', mime: 'image/jpeg' }
      },
    })

    await expect(
      core.invoke('slides:image-thumbs', [...Array.from({ length: 9 }, () => 42)]),
    ).resolves.toEqual(Array.from({ length: 8 }, () => null))
    expect(decoded).toEqual([])
  })

  it('resolves Docs link targets against the active document before delegating to the host', async () => {
    const documentPath = join(dir, 'source.docx')
    const linkedPath = join(dir, 'linked.pdf')
    writeFileSync(documentPath, await buildDocx({ bodyXml: '<w:p/>' }))
    writeFileSync(linkedPath, 'pdf')
    const opened: string[] = []
    const { core } = createRuntime({
      openLinkSource: async (filePath) => {
        opened.push(filePath)
        return true
      },
    })
    const context = {
      transport: 'web' as const,
      senderId: 1,
    }

    await core.invoke('docs:open-path', documentPath, context)
    await expect(core.invoke('docs:open-link-source', 'linked.pdf', context)).resolves.toBe(true)
    await expect(core.invoke('docs:open-link-source', 'missing.pdf', context)).resolves.toBe(false)
    await expect(
      core.invoke('docs:open-link-source', 'https://example.com/file.pdf', context),
    ).resolves.toBe(false)
    expect(opened).toEqual([linkedPath])
  })

  it('shares Docs link-source offers and bookmark requests across renderer sessions', async () => {
    const documentPath = join(dir, 'link-source.docx')
    writeFileSync(documentPath, await buildDocx({ bodyXml: '<w:p/>' }))
    const { core } = createRuntime()
    const sourceContext = { transport: 'web' as const, senderId: 31 }
    const unauthorizedContext = { transport: 'web' as const, senderId: 33 }
    const targetContext = {
      transport: 'web' as const,
      senderId: 32,
      broadcast: (channel: string, payload: unknown) => {
        if (channel === 'docs:link-source-mark') {
          void core.invoke(
            API_METHODS.docsLinkSourceMarked,
            [payload, 'forged-bookmark'],
            unauthorizedContext,
          )
          void core.invoke(
            API_METHODS.docsLinkSourceMarked,
            [payload, 'source-bookmark'],
            sourceContext,
          )
        }
      },
    }

    await core.invoke('docs:open-path', documentPath, sourceContext)
    await core.invoke(API_METHODS.docsLinkSourceOffer, 'copy-token', sourceContext)
    await expect(
      core.invoke(API_METHODS.docsLinkSourceClaim, ['copy-token', false], targetContext),
    ).resolves.toEqual({ path: documentPath })
    await expect(
      core.invoke(API_METHODS.docsLinkSourceClaim, ['copy-token', true], targetContext),
    ).resolves.toEqual({ path: documentPath, bookmark: 'source-bookmark' })

    await core.invoke(API_METHODS.docsLinkSourceOffer, null, sourceContext)
    await expect(
      core.invoke(API_METHODS.docsLinkSourceClaim, ['copy-token', false], targetContext),
    ).resolves.toBeNull()
  })

  it.each(['withdraw', 'close', 'switch'] as const)(
    'cancels a pending Docs bookmark claim when its source changes: %s',
    async (change) => {
      const documentPath = join(dir, 'link-source.docx')
      const otherPath = join(dir, 'other.docx')
      const bytes = await buildDocx({ bodyXml: '<w:p/>' })
      writeFileSync(documentPath, bytes)
      writeFileSync(otherPath, bytes)
      const { core } = createRuntime()
      const controller = new AbortController()
      const source = { transport: 'web' as const, senderId: 31, signal: controller.signal }
      await core.invoke('docs:open-path', documentPath, source)
      await core.invoke(API_METHODS.docsLinkSourceOffer, 'copy-token', source)
      const claim = core.invoke(API_METHODS.docsLinkSourceClaim, ['copy-token', true], {
        transport: 'web',
        senderId: 32,
        broadcast: () => {
          void (async () => {
            if (change === 'withdraw')
              await core.invoke(API_METHODS.docsLinkSourceOffer, null, source)
            else if (change === 'close') controller.abort()
            else await core.invoke('docs:open-path', otherPath, source)
            await core.invoke(
              API_METHODS.docsLinkSourceMarked,
              ['copy-token', 'stale-bookmark'],
              source,
            )
          })()
        },
      })
      await expect(claim).resolves.toBeNull()
    },
  )

  it('routes Slides AI document creation through the shared runtime', async () => {
    const calls: unknown[] = []
    const { core } = createRuntime({
      createDocument: async (request, context) => {
        calls.push([request, context.senderId])
        return { ok: true, path: '/tmp/generated.md' }
      },
    })
    const context = {
      transport: 'web' as const,
      senderId: 71,
      meta: { url: 'http://localhost/slides/?new=1' },
    }
    const notes = { type: 'md', title: 'Notes', content: '# Notes' }
    await expect(core.invoke('slides:create-document', notes, context)).resolves.toMatchObject({
      ok: false,
    })
    await core.invoke('slides:consume-pending-open', 1280, context)
    await expect(core.invoke('slides:create-document', null, context)).resolves.toMatchObject({
      ok: false,
    })
    await expect(
      core.invoke(
        'slides:create-document',
        {
          type: 'md',
          title: 'Notes',
          content: '# Notes',
        },
        context,
      ),
    ).resolves.toEqual({ ok: true, path: '/tmp/generated.md' })
    await expect(
      core.invoke(
        'slides:create-document',
        {
          type: 'exe',
          title: 'Notes',
          content: '# Notes',
        },
        context,
      ),
    ).resolves.toMatchObject({ ok: false })
    expect(calls).toEqual([[{ type: 'md', title: 'Notes', content: '# Notes' }, 71]])
  })

  it('registers the Zotero local library API in the shared backend', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 70 }

    expect(core.has(API_METHODS.zoteroLocalSearch)).toBe(true)
    expect(core.has(API_METHODS.zoteroLocalCollections)).toBe(true)
    expect(core.has(API_METHODS.zoteroLocalCollectionItems)).toBe(true)
    expect(core.has(API_METHODS.zoteroLocalCiteData)).toBe(true)
    await expect(core.invoke(API_METHODS.zoteroLocalSearch, '', context)).resolves.toEqual({
      ok: true,
      value: [],
    })
    await expect(
      core.invoke(API_METHODS.zoteroLocalCollectionItems, ['invalid', '', 0], context),
    ).resolves.toMatchObject({ ok: false, errorCode: 'bad-request' })
    await expect(
      core.invoke(API_METHODS.zoteroLocalCiteData, [[], 'apa'], context),
    ).resolves.toMatchObject({ ok: false, errorCode: 'bad-request' })
  })

  it('exposes the Slides clipboard capability through the shared runtime', async () => {
    const { core } = createRuntime({ slidesClipboardProbe: () => true })
    await expect(
      core.invoke(API_METHODS.slidesClipboardProbe, undefined, {
        transport: 'electron',
        senderId: 72,
      }),
    ).resolves.toBe(true)
  })

  it('exports Slides PDFs through the shared runtime and the injected Node renderer', async () => {
    const outputPath = join(dir, 'slides-export.pdf')
    const pdf = Buffer.from('%PDF-1.7\nshared runtime')
    let destroyed = false
    const opened: string[] = []
    const { core } = createRuntime({
      slidesPdfWindow: () => ({
        loadFile: async () => {},
        webContents: {
          executeJavaScript: async () => {},
          printToPDF: async () => pdf,
        },
        destroy: () => {
          destroyed = true
        },
      }),
      onSlidesPdfExported: (_context, path) => {
        opened.push(path)
      },
    })
    const context = {
      transport: 'web' as const,
      senderId: 73,
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showSaveDialog: async () => ({ canceled: false, filePath: outputPath }),
        showMessageBox: async () => ({ response: 1 }),
      },
    }

    await expect(
      core.invoke(API_METHODS.slidesPickExportPdfPath, 'Deck.pdf', context),
    ).resolves.toBe(outputPath)
    await expect(
      core.invoke(
        API_METHODS.slidesExportPdf,
        {
          pages: [{ svg: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 9"></svg>' }],
          widthPx: 1600,
          heightPx: 900,
          filePath: outputPath,
        },
        context,
      ),
    ).resolves.toEqual({ ok: true, path: outputPath })

    expect(readFileSync(outputPath)).toEqual(pdf)
    expect(destroyed).toBe(true)
    expect(opened).toEqual([outputPath])
  })

  it('keeps Slides undo and redo history in the shared runtime', async () => {
    const { core } = createRuntime()
    const events: Array<{ channel: string; payload: unknown }> = []
    const context = {
      transport: 'web' as const,
      senderId: 77,
      meta: { url: '/slides/?new=1' },
      emit: (channel: string, payload: unknown) => events.push({ channel, payload }),
    }

    await core.invoke(API_METHODS.slidesConsumePendingOpen, 1280, context)
    const added = (await core.invoke(
      'slides:add-blank-slide',
      { sourceIndex: 0, fitWidthPx: 1280 },
      context,
    )) as { order: string[] }
    expect(added.order).toHaveLength(2)
    expect(events.at(-1)).toEqual({
      channel: 'slides:history-changed',
      payload: { canUndo: true, canRedo: false },
    })

    const undone = (await core.invoke(API_METHODS.slidesUndo, undefined, context)) as unknown[]
    expect(undone).toHaveLength(1)
    expect(events.at(-1)).toEqual({
      channel: 'slides:history-changed',
      payload: { canUndo: false, canRedo: true },
    })

    const redone = (await core.invoke(API_METHODS.slidesRedo, undefined, context)) as unknown[]
    expect(redone).toHaveLength(2)
    expect(events.at(-1)).toEqual({
      channel: 'slides:history-changed',
      payload: { canUndo: true, canRedo: false },
    })
    expect(await core.invoke('slides:is-dirty', undefined, context)).toBe(true)
  })

  it('generates and lands Slides pages with renderer-scoped markers and stable draft paths', async () => {
    const { core, library } = createRuntime()
    const context = { transport: 'web' as const, senderId: 77, meta: { url: '/slides/' } }
    const pageSpec = JSON.stringify({
      elements: [
        {
          type: 'text',
          x: 80,
          y: 60,
          w: 800,
          h: 90,
          paragraphs: [{ runs: [{ text: 'Generated page' }] }],
        },
      ],
    })

    const generated = (await core.invoke(
      'slides:local-page-generate',
      { specJson: pageSpec },
      context,
    )) as { ok: boolean; marker?: string }
    expect(generated.ok).toBe(true)
    expect(generated.marker).toMatch(/^genpptx:/)

    const draft = await core.invoke(
      'slides:local-page-draft',
      { partial: pageSpec, have: 0, fitWidthPx: 1280 },
      context,
    )
    expect(draft).toMatchObject({ elements: 1 })

    const otherRenderer = { ...context, senderId: 78 }
    await expect(
      core.invoke(
        'slides:land-generated-pages',
        [[generated.marker], 1280, 'replace', undefined, 'Generated Deck'],
        otherRenderer,
      ),
    ).resolves.toEqual({ error: 'unknown generated page marker' })

    const replaced = (await core.invoke(
      'slides:land-generated-pages',
      [[generated.marker], 1280, 'replace', undefined, 'Generated Deck'],
      context,
    )) as { path: string; slides: unknown[] }
    const draftPath = replaced.path
    expect(replaced.slides).toHaveLength(1)
    expect(existsSync(draftPath)).toBe(true)
    await expect(
      core.invoke(
        API_METHODS.aiSaveSidecar,
        { topic: 'Generated Deck', styleSkill: 'Use clear hierarchy.', createdAt: 'now' },
        context,
      ),
    ).resolves.toEqual({ ok: true })
    await expect(core.invoke(API_METHODS.aiLoadSidecar, undefined, context)).resolves.toMatchObject(
      {
        topic: 'Generated Deck',
        styleSkill: 'Use clear hierarchy.',
      },
    )

    const nextPage = (await core.invoke(
      'slides:local-page-generate',
      { specJson: pageSpec },
      context,
    )) as { ok: boolean; marker: string }
    const appended = (await core.invoke(
      'slides:land-generated-pages',
      [[nextPage.marker], 1280, 'append', undefined, 'Generated Deck'],
      context,
    )) as { path: string; slides: unknown[]; appendedFrom?: number }
    expect(appended.path).toBe(draftPath)
    expect(appended.appendedFrom).toBe(1)
    expect(appended.slides).toHaveLength(2)

    const replacementPage = (await core.invoke(
      'slides:local-page-generate',
      { specJson: pageSpec },
      context,
    )) as { ok: boolean; marker: string }
    const replacedAt = (await core.invoke(
      'slides:land-generated-pages',
      [[replacementPage.marker], 1280, 'replace_at', 0, 'Generated Deck'],
      context,
    )) as { replacedIndex?: number; slides: unknown[] }
    expect(replacedAt.replacedIndex).toBe(0)
    expect(replacedAt.slides).toHaveLength(2)

    const insertedPage = (await core.invoke(
      'slides:local-page-generate',
      { specJson: pageSpec },
      context,
    )) as { ok: boolean; marker: string }
    const inserted = (await core.invoke(
      'slides:land-generated-pages',
      [[insertedPage.marker], 1280, 'insert_at', 1, 'Generated Deck'],
      context,
    )) as { insertedIndex?: number; slides: unknown[] }
    expect(inserted.insertedIndex).toBe(1)
    expect(inserted.slides).toHaveLength(3)
    expect(library.readRecentFiles()).toContain(draftPath)
  })

  it('applies Electron Slides edits to the host session and shared history', async () => {
    let hostSession:
      | Parameters<
          NonNullable<Parameters<typeof registerEditorRuntimeServices>[1]['onSlidesSessionOpened']>
        >[1]
      | null = null
    const changes: string[] = []
    const { core } = createRuntime({
      getSlidesSession: (context) =>
        context.transport === 'electron' ? (hostSession ?? null) : undefined,
      onSlidesSessionOpened: (context, session) => {
        if (context.transport === 'electron') hostSession = session
      },
      onSlidesSessionChanged: (context) => {
        if (context.transport === 'electron') changes.push('deck')
      },
      onSlidesHistoryChanged: (context) => {
        if (context.transport === 'electron') changes.push('history')
      },
    })
    const context = { transport: 'electron' as const, senderId: 81, meta: { url: '/slides/' } }

    await core.invoke('slides:new-blank', 1280, context)
    expect(hostSession).not.toBeNull()
    const session = hostSession!
    await core.invoke('slides:add-blank-slide', { sourceIndex: 0, fitWidthPx: 1280 }, context)

    expect(session.opened.deck.slides).toHaveLength(2)
    expect(session.undoStack).toHaveLength(1)
    expect(session.undoStack[0]).toMatchObject({ dirty: false, metaDirty: false })
    expect(changes).toEqual(['history', 'deck'])
  })
  it('shares batch history and the presentation-only recent list between automation and editor calls',async()=>{
    const {slides,core,library}=createRuntime()
    const ctx={transport:'web' as const, senderId:812,meta:{url:'/slides/'}}
    await core.invoke('slides:new-blank',1280,ctx)
    const op={op:'duplicateSlide',target:{slide:0}}
    const invalid={op:'duplicateSlide',target:{slide:888}}
    expect(slides.applyTransaction(ctx,{ops:[op],dryRun:true})).toMatchObject({applied:false,dryRun:true})
    expect(await core.invoke('slides:apply-txn',{ops:[op,invalid]},ctx)).toMatchObject({applied:false})
    expect(await core.invoke('slides:undo',undefined,ctx)).toBeNull()
    const result=slides.applyTransaction(ctx,{ops:[op,invalid],isolation:'per_op'})
    expect(result).toMatchObject({applied:true,failures:[{index:1}],records:[{op:'duplicateSlide',target:'0'}]})
    expect(await core.invoke('slides:undo',undefined,ctx)).toHaveLength(1)
    expect(await core.invoke('slides:redo',undefined,ctx)).toHaveLength(2)
    const path=join(dir,'draft.pptx')
    await expect(slides.saveForAutomation(ctx,join(dir,'draft'),false)).resolves.toEqual({path})
    await expect(slides.saveForAutomation(ctx,path,false)).rejects.toThrow('already exists')
    const document=join(dir,'other.docx')
    writeFileSync(document,'unrelated')
    library.recordRecentFile(document)
    expect(await core.invoke('slides:recent')).toEqual([path])
    const renamed=join(dir,'Revised.pptx')
    expect(await core.invoke('slides:rename-file','Revised',ctx)).toMatchObject({ok:true,path:renamed})
    expect(await core.invoke('slides:recent')).toEqual([renamed])
    expect(library.readRecentFiles()).toContain(document)
  })

  it('routes Selection Pane edits through the shared Slides service', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 82, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)

    const add = async (xPx: number) =>
      (await core.invoke(
        'slides:add-element',
        { slideIndex: 0, kind: 'rect', xPx, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
        context,
      )) as { sourceId: string }
    await add(20)
    await add(180)
    let objects = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown>
    >
    const firstId = String(objects[1]?.sourceId)

    const renamed = (await core.invoke(
      'slides:rename-object',
      { slideIndex: 0, sourceId: firstId, name: 'Alpha' },
      context,
    )) as { sourceId: string }
    expect(renamed.sourceId).toBeTruthy()

    objects = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown>
    >
    expect(objects.find((object) => object.name === 'Alpha')?.sourceId).toBe(renamed.sourceId)
    await core.invoke(
      'slides:set-objects-hidden',
      { slideIndex: 0, sourceIds: objects.map((object) => String(object.sourceId)), hidden: true },
      context,
    )
    objects = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown>
    >
    const alphaAfterHide = objects.find((object) => object.name === 'Alpha')!
    await core.invoke(
      'slides:set-objects-locked',
      { slideIndex: 0, sourceIds: [String(alphaAfterHide.sourceId)], locked: true },
      context,
    )
    objects = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown>
    >
    expect(objects).toEqual(
      expect.arrayContaining([expect.objectContaining({ name: 'Alpha', locked: true })]),
    )
    expect(objects).toHaveLength(2)
    expect(objects.every((object) => object.hidden === true)).toBe(true)

    await core.invoke(
      'slides:set-object-order',
      { slideIndex: 0, sourceIds: objects.map((object) => String(object.sourceId)) },
      context,
    )
    objects = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown>
    >
    const alphaAfterOrder = objects.find((object) => object.name === 'Alpha')!
    const moved = await core.invoke(
      'slides:move-object',
      { slideIndex: 0, sourceId: alphaAfterOrder.sourceId, toIndex: 0 },
      context,
    )
    expect(moved).toBeTruthy()
  })

  it('reads and writes object alt text through the shared Slides service', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 83, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const added = (await core.invoke(
      'slides:add-element',
      { slideIndex: 0, kind: 'rect', xPx: 20, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
      context,
    )) as { sourceId: string }

    expect(
      await core.invoke(
        'slides:get-alt-text',
        { slideIndex: 0, sourceId: added.sourceId },
        context,
      ),
    ).toBe('')
    const edited = (await core.invoke(
      'slides:set-alt-text',
      { slideIndex: 0, sourceId: added.sourceId, text: '  An accessible description  ' },
      context,
    )) as { sourceId: string } | null
    expect(edited?.sourceId).toBeTruthy()
    expect(
      await core.invoke(
        'slides:get-alt-text',
        { slideIndex: 0, sourceId: edited!.sourceId },
        context,
      ),
    ).toBe('An accessible description')
  })

  it('serves chart data, chart edits, and theme-derived color schemes through backend-core', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 92, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const added = (await core.invoke(
      'slides:add-chart',
      {
        slideIndex: 0,
        kind: 'bar',
        categories: ['Q1', 'Q2'],
        series: [{ name: 'Sales', values: [12, 18] }],
        xPx: 40,
        yPx: 30,
        wPx: 480,
        hPx: 300,
        fitWidthPx: 1280,
      },
      context,
    )) as { sourceId: string } | null
    expect(added?.sourceId).toBeTruthy()

    const data = await core.invoke('slides:get-chart-data', [0, added!.sourceId], context)
    expect(data).toMatchObject({ categories: ['Q1', 'Q2'] })
    expect(await core.invoke('slides:chart-color-schemes', undefined, context)).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ key: 'colorful', colors: expect.any(Array) }),
      ]),
    )

    const edited = await core.invoke(
      'slides:edit-chart',
      { slideIndex: 0, sourceId: added!.sourceId, title: 'Quarterly sales' },
      context,
    )
    expect(edited).toMatchObject({ slide: expect.any(Object), sourceId: expect.any(String) })
  })

  it('applies shared background edits and can restore a grouped edit batch', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 93, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const background = await core.invoke(
      'slides:edit-background',
      { slideIndex: 0, kind: 'solid', color: '#223344', fitWidthPx: 1280 },
      context,
    )
    expect(background).toMatchObject({ order: expect.any(Array), slides: expect.any(Array) })

    expect(await core.invoke('slides:history-batch-begin', undefined, context)).toBe(true)
    await core.invoke(
      'slides:add-element',
      { slideIndex: 0, kind: 'rect', xPx: 20, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
      context,
    )
    const snapshotId = await core.invoke('slides:history-batch-end', undefined, context)
    expect(typeof snapshotId).toBe('number')
    const restored = await core.invoke('slides:ai-snapshot-restore', snapshotId, context)
    expect(restored).toEqual(expect.any(Array))
  })

  it('settles an interrupted history batch before undoing it', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 930, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    expect(await core.invoke('slides:history-batch-begin', undefined, context)).toBe(true)
    await core.invoke(
      'slides:add-element',
      { slideIndex: 0, kind: 'rect', xPx: 20, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
      context,
    )

    const duringBatch = (await core.invoke('slides:list-objects', 0, context)) as unknown[]
    expect(duringBatch).toHaveLength(1)
    await core.invoke('slides:undo', undefined, context)
    expect(await core.invoke('slides:list-objects', 0, context)).toEqual([])

    await core.invoke('slides:redo', undefined, context)
    expect(await core.invoke('slides:list-objects', 0, context)).toHaveLength(1)
  })

  it('saves, lists, and opens presentation templates through the Node service', async () => {
    const { core } = createRuntime()
    const path = join(dir, 'Templates', 'Quarterly.potx')
    const context = {
      transport: 'web' as const,
      senderId: 94,
      meta: { url: '/slides/' },
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showSaveDialog: async () => ({ canceled: false, filePath: path }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }
    await core.invoke('slides:new-blank', 1280, context)
    expect(await core.invoke('slides:save-as-template', ['Quarterly', undefined], context)).toEqual(
      {
        ok: true,
        path,
      },
    )
    expect(await core.invoke('slides:list-templates', undefined, context)).toEqual(
      expect.arrayContaining([expect.objectContaining({ name: 'Quarterly.potx' })]),
    )

    const opened = await core.invoke('slides:new-from-template', [1280, 'Quarterly.potx'], {
      ...context,
      senderId: 95,
    })
    expect(opened).toMatchObject({ path: '', slides: expect.any(Array) })
  })

  it('routes shape and table text formatting through the shared Slides service', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 84, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const shape = (await core.invoke(
      'slides:add-element',
      { slideIndex: 0, kind: 'rect', xPx: 20, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
      context,
    )) as { sourceId: string }
    expect(
      await core.invoke(
        'slides:change-shape',
        { slideIndex: 0, sourceId: shape.sourceId, prst: 'ellipse' },
        context,
      ),
    ).toBeTruthy()
    expect(
      await core.invoke(
        'slides:set-text-anchor',
        { slideIndex: 0, sourceIds: [shape.sourceId], anchor: 'bottom' },
        context,
      ),
    ).toBeTruthy()

    const table = (await core.invoke(
      'slides:add-table',
      { slideIndex: 0, rows: 2, cols: 2, xPx: 20, yPx: 120, wPx: 200, hPx: 100, fitWidthPx: 1280 },
      context,
    )) as { sourceId: string }
    const cells = [{ row: 0, col: 0 }]
    expect(
      await core.invoke(
        'slides:set-table-cell-anchor',
        { slideIndex: 0, sourceId: table.sourceId, cells, anchor: 'top' },
        context,
      ),
    ).toBeTruthy()
    expect(
      await core.invoke(
        'slides:set-table-cell-margins',
        { slideIndex: 0, sourceId: table.sourceId, cells, margins: { l: 2000 } },
        context,
      ),
    ).toBeTruthy()
    expect(
      await core.invoke(
        'slides:set-table-cell-vert',
        { slideIndex: 0, sourceId: table.sourceId, cells, vert: 'vert' },
        context,
      ),
    ).toBeTruthy()
    expect(
      await core.invoke(
        'slides:set-table-col-width',
        { slideIndex: 0, sourceId: table.sourceId, col: 0, wPx: 150, fitWidthPx: 1280 },
        context,
      ),
    ).toBeTruthy()
    expect(
      await core.invoke(
        'slides:edit-table-style',
        { slideIndex: 0, sourceId: table.sourceId, firstRow: true, bandRow: true },
        context,
      ),
    ).toMatchObject({ slide: expect.any(Object), sourceId: expect.any(String) })
  })

  it('reads and writes safe Slides hyperlinks through the shared service', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 85, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const shape = (await core.invoke(
      'slides:add-element',
      { slideIndex: 0, kind: 'rect', xPx: 20, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
      context,
    )) as { sourceId: string }

    expect(
      await core.invoke(
        'slides:set-link',
        {
          slideIndex: 0,
          sourceId: shape.sourceId,
          target: { kind: 'url', url: 'javascript:alert(1)' },
        },
        context,
      ),
    ).toBeNull()
    expect(
      await core.invoke(
        'slides:set-link',
        {
          slideIndex: 0,
          sourceId: shape.sourceId,
          target: { kind: 'url', url: 'https://example.com/slides' },
        },
        context,
      ),
    ).toBeTruthy()
    const objects = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown>
    >
    const link = await core.invoke('slides:get-link', [0, String(objects[0]?.sourceId)], context)
    expect(link).toEqual({ kind: 'url', url: 'https://example.com/slides' })
  })

  it('inserts renderer-provided picture bytes through the shared Slides service', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 86, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const image = await core.invoke(
      'slides:add-image-bytes',
      {
        slideIndex: 0,
        base64:
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/Zz8AAAAASUVORK5CYII=',
        ext: 'png',
        fitWidthPx: 1280,
        xPx: 20,
        yPx: 20,
        wPx: 120,
        hPx: 80,
      },
      context,
    )
    expect(image).toMatchObject({ slide: expect.any(Object), sourceId: expect.any(String) })
    const objects = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown>
    >
    expect(objects).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ sourceId: (image as { sourceId: string }).sourceId }),
      ]),
    )
  })

  it('compresses pictures with the host codec and restores the original picture on undo', async () => {
    let disposed = false
    const compressed = new Uint8Array([1, 2, 3])
    const { core } = createRuntime({
      slidesImageCodec: () => ({
        size: () => ({ width: 1200, height: 800 }),
        render: () => compressed,
        dispose: () => {
          disposed = true
        },
      }),
    })
    const context = { transport: 'web' as const, senderId: 86, meta: { url: '/slides/' } }
    const original =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/Zz8AAAAASUVORK5CYII='
    await core.invoke('slides:new-blank', 1280, context)
    const image = (await core.invoke(
      'slides:add-image-bytes',
      {
        slideIndex: 0,
        base64: original,
        ext: 'png',
        fitWidthPx: 1280,
        xPx: 20,
        yPx: 20,
        wPx: 120,
        hPx: 80,
      },
      context,
    )) as { sourceId: string }
    expect(
      await core.invoke(
        'slides:compress-pictures',
        {
          slideIndex: 0,
          ppi: 96,
          deleteCropped: true,
        },
        context,
      ),
    ).toMatchObject({ changed: 1 })
    expect(disposed).toBe(true)
    const objects = (await core.invoke('slides:list-objects', 0, context)) as Array<{
      sourceId: string
    }>
    expect(
      await core.invoke(
        'slides:picture-effect-source',
        {
          slideIndex: 0,
          sourceId: objects[0]!.sourceId,
        },
        context,
      ),
    ).toMatchObject({ base64: Buffer.from(compressed).toString('base64') })
    await core.invoke('slides:undo', undefined, context)
    expect(
      await core.invoke(
        'slides:picture-effect-source',
        {
          slideIndex: 0,
          sourceId: image.sourceId,
        },
        context,
      ),
    ).toMatchObject({ base64: original })
  })

  it('discards a compression result if a slide changes while its image is encoded', async () => {
    let resumeEncoding!: () => void
    let encodingStarted!: () => void
    const encoding = new Promise<void>((resolve) => {
      encodingStarted = resolve
    })
    const resumed = new Promise<void>((resolve) => {
      resumeEncoding = resolve
    })
    let disposed = false
    const { core } = createRuntime({
      slidesImageCodec: () => ({
        size: () => ({ width: 1200, height: 800 }),
        render: async () => {
          encodingStarted()
          await resumed
          return new Uint8Array([1, 2, 3])
        },
        dispose: () => {
          disposed = true
        },
      }),
    })
    const context = { transport: 'web' as const, senderId: 86, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    await core.invoke(
      'slides:add-image-bytes',
      {
        slideIndex: 0,
        base64:
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/Zz8AAAAASUVORK5CYII=',
        ext: 'png',
        fitWidthPx: 1280,
        xPx: 20,
        yPx: 20,
        wPx: 120,
        hPx: 80,
      },
      context,
    )
    const result = core.invoke(
      'slides:compress-pictures',
      {
        slideIndex: 0,
        ppi: 96,
        deleteCropped: true,
      },
      context,
    )
    const rejected = expect(result).rejects.toThrow('presentation changed during compression')
    await encoding
    await core.invoke('slides:add-blank-slide', { sourceIndex: 0, fitWidthPx: 1280 }, context)
    resumeEncoding()
    await rejected
    expect(disposed).toBe(true)
    const slides = (await core.invoke('slides:get-render-slides', 1280, context)) as unknown[]
    expect(slides).toHaveLength(2)
  })

  it('reads and updates Slides view settings through the shared session', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 861, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const initial = (await core.invoke('slides:get-view-settings', undefined, context)) as {
      snapToGrid: boolean
      gridSpacingEmu: number
    }
    expect(
      await core.invoke(
        'slides:set-view-settings',
        { snapToGrid: !initial.snapToGrid, gridSpacingEmu: 800000 },
        context,
      ),
    ).toBe(true)
    expect(await core.invoke('slides:get-view-settings', undefined, context)).toMatchObject({
      snapToGrid: !initial.snapToGrid,
      gridSpacingEmu: 800000,
    })
    // Desktop grid and guide preferences survive undo and are deferred in a read-only deck.
    expect(await core.invoke('slides:undo', undefined, context)).toBeNull()
    await core.invoke('slides:set-read-only', true, context)
    expect(await core.invoke('slides:set-view-settings', { gridSpacingEmu: 400000 }, context)).toBe(false)
    expect(await core.invoke('slides:get-view-settings', undefined, context)).toMatchObject({ gridSpacingEmu: 800000 })
    await core.invoke('slides:set-read-only', false, context)
    expect(await core.invoke('slides:get-view-settings', undefined, context)).toMatchObject({
      snapToGrid: !initial.snapToGrid,
      gridSpacingEmu: 400000,
    })
  })

  it('handles image and model file dialogs in the shared Slides service', async () => {
    const { core } = createRuntime()
    const picturePath = join(dir, 'picture.png')
    const modelPath = join(dir, 'model.glb')
    writeFileSync(
      picturePath,
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/Zz8AAAAASUVORK5CYII=',
        'base64',
      ),
    )
    writeFileSync(modelPath, Buffer.from([0x67, 0x6c, 0x54, 0x46]))
    const selections = [picturePath, picturePath, modelPath]
    const context = {
      transport: 'web' as const,
      senderId: 87,
      meta: { url: '/slides/' },
      dialog: {
        showOpenDialog: async () => ({ canceled: false, filePaths: [selections.shift()!] }),
        showSaveDialog: async () => ({ canceled: true }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }

    await core.invoke('slides:new-blank', 1280, context)
    expect(await core.invoke('slides:pick-picture-file', undefined, context)).toMatchObject({
      ext: 'png',
      base64: expect.any(String),
    })
    const inserted = await core.invoke('slides:insert-image', [0, 1280], context)
    expect(inserted).toMatchObject({ slide: expect.any(Object), sourceId: expect.any(String) })
    expect(await core.invoke('slides:pick-model3d', undefined, context)).toMatchObject({
      name: 'model.glb',
      bytes: new Uint8Array([0x67, 0x6c, 0x54, 0x46]),
    })
  })

  it('keeps Slides media and image export file operations in the Node service', async () => {
    const { core } = createRuntime()
    const exportDir = join(dir, 'exports')
    const soundPath = join(dir, 'transition.wav')
    const actionPath = join(dir, 'notes.txt')
    const pdfPath = join(dir, 'slides.pdf')
    const videoPath = join(dir, 'slides.mp4')
    const picturePath = join(dir, 'picture.png')
    const image =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/Zz8AAAAASUVORK5CYII='
    writeFileSync(soundPath, Buffer.from('RIFF-wave'))
    writeFileSync(actionPath, 'open after confirmation')
    mkdirSync(exportDir)
    const openSelections = [exportDir, soundPath, actionPath]
    const saveSelections = [pdfPath, videoPath, picturePath]
    const context = {
      transport: 'web' as const,
      senderId: 88,
      meta: { url: '/slides/' },
      dialog: {
        showOpenDialog: async () => ({
          canceled: false,
          filePaths: [openSelections.shift()!],
        }),
        showSaveDialog: async () => ({
          canceled: false,
          filePath: saveSelections.shift()!,
        }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }

    expect(await core.invoke('slides:pick-export-dir', undefined, context)).toBe(exportDir)
    const exported = await core.invoke(
      'slides:export-images',
      { dir: exportDir, baseName: 'Deck', pngsBase64: [image] },
      context,
    )
    expect(exported).toMatchObject({ ok: true, paths: [join(exportDir, 'Deck-01.png')] })
    expect(readFileSync(join(exportDir, 'Deck-01.png'))).toEqual(Buffer.from(image, 'base64'))
    expect(await core.invoke('slides:pick-sound-file', 'Pick sound', context)).toMatchObject({
      name: 'transition.wav',
      wavBase64: Buffer.from('RIFF-wave').toString('base64'),
    })
    expect(
      await core.invoke(
        'slides:pick-action-file',
        ['file', { title: 'Link file', filter: 'Files' }],
        context,
      ),
    ).toMatchObject({
      name: 'notes.txt',
      target: expect.stringMatching(/^file:/),
    })
    expect(await core.invoke('slides:pick-export-pdf-path', 'slides.pdf', context)).toBe(pdfPath)
    expect(await core.invoke('slides:pick-export-video-path', 'slides.mp4', context)).toBe(
      videoPath,
    )
    expect(
      await core.invoke(
        'slides:save-picture',
        { defaultName: 'Picture', pngBase64: image },
        context,
      ),
    ).toEqual({ ok: true, path: picturePath })
    expect(readFileSync(picturePath)).toEqual(Buffer.from(image, 'base64'))
  })

  it('imports an outline file into the shared Slides session as one undoable edit', async () => {
    const { core } = createRuntime()
    const path = join(dir, 'outline.txt')
    writeFileSync(path, 'Introduction\n\tOverview\nConclusion', 'utf8')
    const context = {
      transport: 'web' as const,
      senderId: 89,
      meta: { url: '/slides/' },
      dialog: {
        showOpenDialog: async () => ({ canceled: false, filePaths: [path] }),
        showSaveDialog: async () => ({ canceled: true }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }
    await core.invoke('slides:new-blank', 1280, context)

    expect(
      await core.invoke('slides:import-outline', { afterIndex: 0, fitWidthPx: 1280 }, context),
    ).toMatchObject({ index: 1, count: 2, order: expect.any(Array), slides: expect.any(Array) })
    expect(await core.invoke('slides:get-render-slides', undefined, context)).toHaveLength(3)
    await core.invoke('slides:undo', undefined, context)
    expect(await core.invoke('slides:get-render-slides', undefined, context)).toHaveLength(1)
  })

  it('serves Slides chat attachments through Node with per-renderer path grants', async () => {
    const { core } = createRuntime()
    const allowedPath = join(dir, 'attachment.md')
    const ungrantedPath = join(dir, 'private.md')
    writeFileSync(allowedPath, '# Shared attachment\nA paragraph for the model.')
    writeFileSync(ungrantedPath, 'private')
    const context = {
      transport: 'web' as const,
      senderId: 90,
      meta: { url: '/slides/' },
      dialog: {
        showOpenDialog: async () => ({ canceled: false, filePaths: [allowedPath] }),
        showSaveDialog: async () => ({ canceled: true }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }

    expect(await core.invoke('slides:files-read', [ungrantedPath, 0, 100], context)).toMatchObject({
      ok: false,
    })
    expect(await core.invoke('slides:files-pick', undefined, context)).toMatchObject({
      accepted: [expect.objectContaining({ name: 'attachment.md' })],
    })
    expect(await core.invoke('slides:files-read', [allowedPath, 0, 12], context)).toMatchObject({
      ok: true,
      totalChars: expect.any(Number),
      text: '# Shared att',
    })
    expect(
      await core.invoke('slides:files-read', [allowedPath, 12, 100], { ...context, senderId: 91 }),
    ).toMatchObject({ ok: false })
  })

  it('streams Slides MP4 output to the save path selected by its renderer', async () => {
    const { core } = createRuntime()
    const path = join(dir, 'presentation.mp4')
    const context = {
      transport: 'web' as const,
      senderId: 92,
      meta: { url: '/slides/' },
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showSaveDialog: async () => ({ canceled: false, filePath: path }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }
    expect(await core.invoke('slides:pick-export-video-path', 'presentation.mp4', context)).toBe(
      path,
    )
    const id = (await core.invoke('slides:video-file-open', path, context)) as number
    await expect(
      core.invoke(
        'slides:video-file-write',
        { id, position: 0, data: new Uint8Array([71, 69, 78, 79]) },
        { ...context, senderId: 93 },
      ),
    ).rejects.toThrow('video export: file handle closed')
    await core.invoke(
      'slides:video-file-write',
      { id, position: 4, data: new Uint8Array([70, 70]) },
      context,
    )
    await core.invoke(
      'slides:video-file-write',
      { id, position: 0, data: new Uint8Array([71, 69, 78, 79]) },
      context,
    )
    await core.invoke('slides:video-file-close', [id, false], context)
    expect(readFileSync(path).toString('ascii')).toBe('GENOFF')
    await expect(
      core.invoke('slides:video-file-open', join(dir, 'other.mp4'), context),
    ).rejects.toThrow('Choose a video export path before opening the output file.')
  })

  it('shares internal Slides element and slide clipboards through the core', async () => {
    const { core } = createRuntime()
    const source = { transport: 'web' as const, senderId: 94, meta: { url: '/slides/' } }
    const target = { transport: 'web' as const, senderId: 95, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, source)
    await core.invoke('slides:new-blank', 1280, target)
    const shape = (await core.invoke(
      'slides:add-element',
      { slideIndex: 0, kind: 'rect', xPx: 30, yPx: 20, wPx: 140, hPx: 80, fitWidthPx: 1280 },
      source,
    )) as { sourceId: string }

    expect(await core.invoke('slides:copy-slides', { slideIndexes: [0] }, source)).toBe(true)
    expect(
      await core.invoke(
        'slides:copy-elements',
        { slideIndex: 0, sourceIds: [shape.sourceId], clipboardToken: 'copy-shape' },
        source,
      ),
    ).toBe(1)
    expect(await core.invoke('slides:has-slide-clipboard', undefined, target)).toBe(false)
    expect(await core.invoke('slides:clipboard-external', undefined, target)).toEqual({ kind: 'internal' })
    expect(await core.invoke('slides:clipboard-contents', undefined, source)).toMatchObject({
      source: 'elements',
    })
    expect(
      await core.invoke('slides:paste-elements', { slideIndex: 0, fitWidthPx: 1280 }, target),
    ).toMatchObject({ slide: expect.any(Object), sourceIds: [expect.any(String)] })

    expect(await core.invoke('slides:copy-slides', { slideIndexes: [0] }, source)).toBe(true)
    expect(await core.invoke('slides:has-slide-clipboard', undefined, target)).toBe(true)
    expect(
      await core.invoke(
        'slides:paste-slide',
        { afterIndex: 0, fitWidthPx: 1280, mode: 'source' },
        target,
      ),
    ).toMatchObject({ index: 1, count: 1, order: expect.any(Array), slides: expect.any(Array) })
    expect(
      await core.invoke('slides:repaste-slide', { fitWidthPx: 1280, mode: 'theme' }, target),
    ).toMatchObject({ index: 1, count: 1 })
  })

  it('shares Slides read-only state and playback timing through the core', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 87, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    expect(await core.invoke('slides:get-show-timing', 0, context)).toMatchObject({
      advanceOnClick: true,
      advanceMs: null,
      narrationIds: [],
    })
    expect(await core.invoke('slides:set-read-only-recommended', true, context)).toBe(true)
    expect(await core.invoke('slides:get-read-only', undefined, context)).toMatchObject({
      recommended: true,
      readOnly: false,
    })
    await core.invoke('slides:set-read-only', true, context)
    expect(await core.invoke('slides:get-read-only', undefined, context)).toMatchObject({
      readOnly: true,
      asked: true,
    })
    expect(
      await core.invoke(
        'slides:add-element',
        { slideIndex: 0, kind: 'rect', xPx: 20, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
        context,
      ),
    ).toBeNull()
  })

  it('serves Slides notes and handout print data through the shared Node service', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 90, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    expect(await core.invoke('slides:notes-page-texts', [0, 5], context)).toHaveLength(2)
    expect(await core.invoke('slides:handout-page-texts', 2, context)).toMatchObject({
      page: expect.any(Object),
      pages: expect.any(Array),
    })
    expect(await core.invoke('slides:handout-setup', undefined, context)).toBeTruthy()
    expect(await core.invoke('slides:notes-page-frames', undefined, context)).toMatchObject({
      frames: expect.any(Object),
      fromMaster: expect.any(Boolean),
    })
  })

  it('edits a default notes master through backend-core and keeps its first edit undoable', async () => {
    const openedSession: {
      current?: {
        opened: { archive: { readText(path: string): string | null } }
        masterEdit?: { partPath: string; page?: { pending?: boolean } } | null
      }
    } = {}
    const { core } = createRuntime({
      onSlidesSessionOpened: (_context, session) => {
        openedSession.current = session
      },
    })
    const context = { transport: 'web' as const, senderId: 91, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)

    const entered = (await core.invoke('slides:master-enter', [1280, 'notes'], context)) as {
      view: string
      items: Array<{ partPath: string }>
    } | null
    expect(entered?.view).toBe('notes')
    expect(entered?.items).toHaveLength(1)
    expect(openedSession.current?.masterEdit?.page?.pending).toBe(true)

    const added = await core.invoke(
      'slides:master-add-element',
      {
        kind: 'textbox',
        xPx: 24,
        yPx: 24,
        wPx: 240,
        hPx: 48,
        fitWidthPx: 1280,
        paragraphs: [],
      },
      context,
    )
    expect(added).toMatchObject({ slide: expect.any(Object), sourceId: expect.any(String) })
    const partPath = openedSession.current?.masterEdit?.partPath
    expect(openedSession.current?.masterEdit?.page?.pending).toBe(false)
    expect(partPath && openedSession.current?.opened.archive.readText(partPath)).toBeTruthy()

    await core.invoke('slides:master-close', undefined, context)
    await core.invoke('slides:undo', undefined, context)
    expect(partPath && openedSession.current?.opened.archive.readText(partPath)).toBeNull()
  })

  it('keeps Slides custom-geometry previews in one shared undo step', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 88, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const shape = (await core.invoke(
      'slides:add-element',
      { slideIndex: 0, kind: 'rect', xPx: 20, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
      context,
    )) as { sourceId: string }
    const pathPx = {
      w: 120,
      h: 80,
      cmds: [
        { op: 'M', pts: [0, 0] },
        { op: 'L', pts: [120, 0] },
        { op: 'L', pts: [120, 80] },
        { op: 'L', pts: [0, 80] },
        { op: 'Z', pts: [] },
      ],
    }
    const base = { slideIndex: 0, sourceId: shape.sourceId, pathPx, fitWidthPx: 1280 }
    expect(
      await core.invoke('slides:set-shape-geometry', { ...base, preview: true }, context),
    ).toBeTruthy()
    expect(
      await core.invoke('slides:set-shape-geometry', { ...base, preview: false }, context),
    ).toBeTruthy()
    expect(await core.invoke('slides:undo', undefined, context)).toHaveLength(1)
  })

  it('compiles and applies Slides edit scripts in the shared service', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 89, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const shape = (await core.invoke(
      'slides:add-element',
      { slideIndex: 0, kind: 'rect', xPx: 20, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
      context,
    )) as { sourceId: string }
    const result = await core.invoke(
      'slides:apply-edit-script',
      {
        slideIndex: 0,
        fitWidthPx: 1280,
        boxes: [],
        edits: [{ kind: 'fill', id: shape.sourceId, fill: '#FF0000' }],
      },
      context,
    )
    expect(result).toMatchObject({ slide: expect.any(Object) })
  })

  it('edits members of a Slides group through the shared service', async () => {
    const { core } = createRuntime()
    const context = { transport: 'web' as const, senderId: 83, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, context)
    const add = async (xPx: number) =>
      core.invoke(
        'slides:add-element',
        { slideIndex: 0, kind: 'rect', xPx, yPx: 10, wPx: 120, hPx: 80, fitWidthPx: 1280 },
        context,
      )
    await add(20)
    await add(180)
    const beforeGroup = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown>
    >
    const groupedResult = await core.invoke(
      'slides:group-elements',
      { slideIndex: 0, sourceIds: beforeGroup.map((object) => String(object.sourceId)) },
      context,
    )
    expect(groupedResult).toBeTruthy()
    const grouped = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown> & { children?: Array<Record<string, unknown>> }
    >
    expect(grouped).toHaveLength(1)
    await core.invoke(
      'slides:set-objects-hidden',
      { slideIndex: 0, sourceIds: [String(grouped[0]?.sourceId)], hidden: true },
      context,
    )
    const hiddenGroups = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown> & { children?: Array<Record<string, unknown>> }
    >
    expect(hiddenGroups[0]).toMatchObject({ kind: 'group', hidden: true })
    expect(hiddenGroups[0]?.children).toHaveLength(2)
    await core.invoke(
      'slides:set-objects-hidden',
      { slideIndex: 0, sourceIds: [String(hiddenGroups[0]?.sourceId)], hidden: false },
      context,
    )
    const visibleGroups = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown> & { children?: Array<Record<string, unknown>> }
    >
    const group = visibleGroups[0]!
    const member = group.children?.[0]
    expect(member).toBeTruthy()
    const edited = await core.invoke(
      'slides:edit-group-member',
      {
        slideIndex: 0,
        groupId: String(group.key ?? group.sourceId),
        members: [String(member!.nvId)],
        edit: { name: 'Nested' },
      },
      context,
    )
    expect(edited).toBeTruthy()
    const after = (await core.invoke('slides:list-objects', 0, context)) as Array<
      Record<string, unknown> & { children?: Array<Record<string, unknown>> }
    >
    expect(after[0]?.children?.map((child) => child.name)).toContain('Nested')
    expect(
      await core.invoke(
        'slides:ungroup-element',
        { slideIndex: 0, sourceId: String(after[0]?.sourceId) },
        context,
      ),
    ).toBeTruthy()
    expect(await core.invoke('slides:list-objects', 0, context)).toHaveLength(2)
  })

  it('runs Slides duplicate, reorder, and delete operations in core', async () => {
    const { core } = createRuntime()
    const context = {
      transport: 'web' as const,
      senderId: 79,
      meta: { url: '/slides/?new=1' },
    }

    await core.invoke(API_METHODS.slidesConsumePendingOpen, 1280, context)
    await core.invoke('slides:add-blank-slide', { sourceIndex: 0, fitWidthPx: 1280 }, context)
    expect(
      await core.invoke('slides:set-transition', { slideIndex: 0, kind: 'fade' }, context),
    ).toBe(true)
    expect(await core.invoke('slides:apply-transition-to-all', 0, context)).toBe(true)
    expect(
      await core.invoke(
        'slides:set-advance-times',
        { times: [{ slideIndex: 1, ms: 4000 }] },
        context,
      ),
    ).toBe(true)
    const duplicated = (await core.invoke(
      API_METHODS.slidesDuplicateSlides,
      { slideIndexes: [0, 1], fitWidthPx: 1280 },
      context,
    )) as { order: string[]; index: number }
    expect(duplicated.order).toHaveLength(4)
    expect(duplicated.index).toBe(2)

    const moved = (await core.invoke(
      API_METHODS.slidesMoveSlides,
      { slideIndexes: [0, 1], insertAt: 4 },
      context,
    )) as { order: string[]; sections: unknown[] }
    expect(moved.order).toHaveLength(4)
    expect(Array.isArray(moved.sections)).toBe(true)

    const deleted = (await core.invoke(
      API_METHODS.slidesDeleteSlides,
      { slideIndexes: [1] },
      context,
    )) as { order: string[] }
    expect(deleted.order).toHaveLength(3)
    const restored = (await core.invoke(API_METHODS.slidesUndo, undefined, context)) as unknown[]
    expect(restored).toHaveLength(4)
  })

  it('edits Slides fills and table cells through shared transactions', async () => {
    const { core } = createRuntime()
    const context = {
      transport: 'web' as const,
      senderId: 80,
      meta: { url: '/slides/?new=1' },
    }

    await core.invoke(API_METHODS.slidesConsumePendingOpen, 1280, context)
    const added = (await core.invoke(
      'slides:add-element',
      {
        slideIndex: 0,
        fitWidthPx: 1280,
        kind: 'textbox',
        xPx: 40,
        yPx: 40,
        wPx: 480,
        hPx: 120,
        text: 'Fill target',
      },
      context,
    )) as { sourceId: string }
    expect(
      await core.invoke(
        API_METHODS.slidesEditFill,
        {
          slideIndex: 0,
          sourceId: added.sourceId,
          fill: { gradient: { from: '#FFFFFF', to: '#000000', angleDeg: 45 } },
        },
        context,
      ),
    ).not.toBeNull()

    const table = (await core.invoke(
      API_METHODS.slidesAddTable,
      {
        slideIndex: 0,
        rows: 2,
        cols: 2,
        fitWidthPx: 1280,
        xPx: 40,
        yPx: 200,
        wPx: 500,
        hPx: 180,
      },
      context,
    )) as { sourceId: string }
    expect(table.sourceId).toBeTruthy()
    const edited = await core.invoke(
      API_METHODS.slidesEditTableCell,
      {
        slideIndex: 0,
        sourceId: table.sourceId,
        row: 0,
        col: 0,
        paragraphs: [{ runs: [{ text: 'Shared table edit' }] }],
      },
      context,
    )
    expect(edited).not.toBeNull()
    expect(await core.invoke(API_METHODS.slidesUndo, undefined, context)).not.toBeNull()
  })

  it('applies Slides text formatting through shared transaction operations', async () => {
    const { core } = createRuntime()
    const events: Array<{ channel: string; payload: unknown }> = []
    const context = {
      transport: 'web' as const,
      senderId: 78,
      meta: { url: '/slides/?new=1' },
      emit: (channel: string, payload: unknown) => events.push({ channel, payload }),
    }

    await core.invoke(API_METHODS.slidesConsumePendingOpen, 1280, context)
    const added = (await core.invoke(
      'slides:add-element',
      {
        slideIndex: 0,
        fitWidthPx: 1280,
        kind: 'textbox',
        xPx: 40,
        yPx: 40,
        wPx: 480,
        hPx: 120,
        text: 'Shared Slides runtime',
      },
      context,
    )) as { sourceId: string }
    expect(added.sourceId).toBeTruthy()

    const replaced = (await core.invoke(
      API_METHODS.slidesFindReplace,
      { find: 'Shared Slides', replace: 'Core Slides', slideIndex: 0 },
      context,
    )) as { count: number; update: unknown }
    expect(replaced.count).toBe(1)
    expect(replaced.update).not.toBeNull()

    const formatted = await core.invoke(
      API_METHODS.slidesSetElementFont,
      { slideIndex: 0, sourceIds: [added.sourceId], bold: true, fontSizePt: 24 },
      context,
    )
    expect(formatted).not.toBeNull()
    expect(await core.invoke('slides:is-dirty', undefined, context)).toBe(true)
    expect(await core.invoke(API_METHODS.slidesUndo, undefined, context)).not.toBeNull()

    const transform = {
      slideIndex: 0,
      sourceId: added.sourceId,
      fitWidthPx: 1280,
      xPx: 80,
      yPx: 90,
      wPx: 480,
      hPx: 120,
      rotationDeg: 12,
    }
    expect(
      await core.invoke(API_METHODS.slidesEditTransform, { ...transform, preview: true }, context),
    ).not.toBeNull()
    expect(
      await core.invoke(API_METHODS.slidesEditTransform, { ...transform, preview: false }, context),
    ).not.toBeNull()
    expect(events.at(-1)).toEqual({
      channel: 'slides:history-changed',
      payload: { canUndo: true, canRedo: false },
    })

    await core.invoke(API_METHODS.slidesUndo, undefined, context)
    expect(events.at(-1)).toEqual({
      channel: 'slides:history-changed',
      payload: { canUndo: true, canRedo: true },
    })
    await core.invoke(API_METHODS.slidesUndo, undefined, context)
    expect(events.at(-1)).toEqual({
      channel: 'slides:history-changed',
      payload: { canUndo: true, canRedo: true },
    })
    await core.invoke(API_METHODS.slidesUndo, undefined, context)
    expect(events.at(-1)).toEqual({
      channel: 'slides:history-changed',
      payload: { canUndo: false, canRedo: true },
    })
  })

  it('consumes a launch document once and writes only to its opened path', async () => {
    const { core, library } = createRuntime()
    const filePath = join(dir, 'report.docx')
    const original = Buffer.from('original document bytes')
    writeFileSync(filePath, original)
    let handedOff: Buffer | null = null
    const context = {
      transport: 'web' as const,
      senderId: 7,
      meta: { url: '/docs/?path=' + encodeURIComponent(filePath) },
      handoffBytes: (bytes: Uint8Array) => {
        handedOff = Buffer.from(bytes)
        return 'genoffice-docx-media://handoff/test-token'
      },
    }

    const opened = (await core.invoke(API_METHODS.docsConsumePendingOpen, undefined, context)) as {
      path: string
      name: string
      dataUrl: string
      hash: string
    }
    expect(opened).toMatchObject({ path: filePath, name: 'report.docx' })
    expect(opened.dataUrl).toBe('genoffice-docx-media://handoff/test-token')
    expect(handedOff).toEqual(original)
    const originalHash = createHash('sha256').update(original).digest('hex')
    expect(readFileSync(join(dir, 'originals', `${originalHash}.docx`))).toEqual(original)
    expect(library.readRecentFiles()).toContain(filePath)
    expect(await core.invoke(API_METHODS.docsConsumePendingOpen, undefined, context)).toBeNull()

    const next = new Uint8Array(Buffer.from('saved document bytes'))
    const saved = (await core.invoke(API_METHODS.docsSave, [filePath, next, false], context)) as {
      ok: boolean
    }
    expect(saved.ok).toBe(true)
    expect(readFileSync(filePath)).toEqual(Buffer.from(next))

    const refused = (await core.invoke(
      API_METHODS.docsSave,
      [join(dir, 'other.docx'), next, false],
      context,
    )) as { ok: boolean; error?: string }
    expect(refused).toMatchObject({ ok: false, error: 'save target is not an opened document' })
  })

  it('adopts an Electron Docs open into the shared save lifecycle', async () => {
    const { core, docsRuntime } = createRuntime({
      canDocsWritePath: (senderId) => senderId === 88,
    })
    const filePath = join(dir, 'adopted.docx')
    const initialBytes = Buffer.from('opened by the Docs main process')
    const savedBytes = Buffer.from('saved by backend-core')
    writeFileSync(filePath, initialBytes)
    const context = {
      transport: 'electron' as const,
      senderId: 88,
      meta: { url: 'genoffice-app://docs/index.html' },
    }
    docsRuntime.adoptDocsOpenedDocument(context, {
      path: filePath,
      hash: createHash('sha256').update(initialBytes).digest('hex'),
      encrypted: false,
    })
    await expect(core.invoke('docs:file-info', undefined, context)).resolves.toMatchObject({
      path: filePath,
      sizeBytes: initialBytes.length,
      createdMs: expect.any(Number),
      modifiedMs: expect.any(Number),
    })
    const controller = new AbortController()
    const liveContext = { ...context, signal: controller.signal }

    await expect(
      core.invoke(API_METHODS.docsSave, [filePath, savedBytes, false], liveContext),
    ).resolves.toMatchObject({ ok: true })
    expect(readFileSync(filePath)).toEqual(savedBytes)
    controller.abort()
    await expect(
      core.invoke(API_METHODS.docsSave, [filePath, Buffer.from('late write'), false], liveContext),
    ).resolves.toMatchObject({ ok: false })
    expect(readFileSync(filePath)).toEqual(savedBytes)
  })

  it('saves through core Save As and tracks a path moved into a project folder', async () => {
    const selectedPath = join(dir, 'selected.docx')
    const movedPath = join(dir, 'project', 'selected.docx')
    const savedDocuments: Array<{ path: string; hash: string; encrypted: boolean }> = []
    const { core } = createRuntime({
      canDocsWritePath: (senderId) => senderId === 93,
      onDocsSaved: async (_context, document) => {
        savedDocuments.push(document)
        mkdirSync(join(dir, 'project'))
        renameSync(document.path, movedPath)
        return movedPath
      },
    })
    const initialBytes = Buffer.from(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>Save As</w:t></w:r></w:p>' }),
    )
    const context = {
      transport: 'electron' as const,
      senderId: 93,
      meta: { url: 'genoffice-app://docs/index.html' },
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showSaveDialog: async () => ({ canceled: false, filePath: selectedPath }),
        showMessageBox: async () => ({ response: 1 }),
      },
    }

    await expect(
      core.invoke(API_METHODS.docsSaveAs, ['selected.docx', initialBytes, null], context),
    ).resolves.toMatchObject({ ok: true, path: movedPath })
    expect(savedDocuments).toMatchObject([{ path: selectedPath, encrypted: false }])
    expect(readFileSync(movedPath)).toEqual(initialBytes)

    const nextBytes = Buffer.from(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>Saved again</w:t></w:r></w:p>' }),
    )
    await expect(
      core.invoke(API_METHODS.docsSave, [movedPath, nextBytes, false], context),
    ).resolves.toMatchObject({ ok: true })
    expect(readFileSync(movedPath)).toEqual(nextBytes)
  })

  it('keeps non-DOCX Save As selections on the renderer export flow', async () => {
    const exportPath = join(dir, 'report.pdf')
    let selectedExport: [string, string] | null = null
    const { core } = createRuntime({
      docsSaveAsDialogOptions: () => ({
        title: 'Save As',
        filters: [
          { name: 'Word documents', extensions: ['docx'] },
          { name: 'PDF', extensions: ['pdf'] },
        ],
      }),
      docsSaveAsExportFormat: (filePath) =>
        filePath.toLowerCase().endsWith('.pdf') ? 'pdf' : null,
      onDocsExportSelected: async (_context, filePath, format) => {
        selectedExport = [filePath, format]
        return true
      },
    })
    const context = {
      transport: 'electron' as const,
      senderId: 94,
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showSaveDialog: async () => ({ canceled: false, filePath: exportPath }),
        showMessageBox: async () => ({ response: 1 }),
      },
    }

    await expect(
      core.invoke(API_METHODS.docsSaveAs, ['report.docx', Buffer.from('docx'), null], context),
    ).resolves.toEqual({ ok: false, exportAs: 'pdf', path: exportPath })
    expect(selectedExport).toEqual([exportPath, 'pdf'])
    expect(existsSync(exportPath)).toBe(false)
  })

  it('retries a pending encrypted Docs open through the shared runtime', async () => {
    const openedDocuments: Array<{ path: string; hash: string; encrypted: boolean }> = []
    const { core, docsRuntime, library } = createRuntime({
      canDocsWritePath: (senderId) => senderId === 89,
      onDocsOpened: (_context, document) => {
        openedDocuments.push(document)
      },
    })
    const filePath = join(dir, 'protected.docx')
    const plain = Buffer.from(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>protected</w:t></w:r></w:p>' }),
    )
    const encrypted = encryptDocx(plain, 'correct horse')
    writeFileSync(filePath, encrypted)
    const context = {
      transport: 'electron' as const,
      senderId: 89,
      meta: { url: 'genoffice-app://docs/index.html' },
    }
    await expect(docsRuntime.openDocsDocument(context, filePath)).resolves.toMatchObject({
      needsPassword: true,
      path: filePath,
    })

    await expect(
      core.invoke(API_METHODS.docsOpenDecrypt, [filePath, 'wrong'], context),
    ).resolves.toMatchObject({ ok: false, reason: 'wrong-password' })
    const originalOnDisk = readFileSync(filePath)
    const originalHash = createHash('sha256').update(originalOnDisk).digest('hex')
    expect(existsSync(join(dir, 'originals', `${originalHash}.docx`))).toBe(false)
    await expect(
      core.invoke(API_METHODS.docsOpenDecrypt, [filePath, 'correct horse'], context),
    ).resolves.toMatchObject({
      ok: true,
      result: { path: filePath, encrypted: true },
    })

    expect(openedDocuments).toMatchObject([{ path: filePath, encrypted: true }])
    expect(readFileSync(join(dir, 'originals', `${originalHash}.docx`))).toEqual(originalOnDisk)
    expect(library.readRecentFiles()).toContain(filePath)
    await expect(
      core.invoke(API_METHODS.docsOpenDecrypt, [filePath, 'correct horse'], context),
    ).resolves.toMatchObject({ ok: false, error: 'docs: path not pending decrypt' })
  }, 30_000)

  it('saves password intents and recovery copies using the shared disk password state', async () => {
    const { core } = createRuntime()
    const filePath = join(dir, 'protected.docx')
    const original = readFileSync(
      new URL('../../../apps/docs/tests/pagination-corpus/docx/kitchen-sink.docx', import.meta.url),
    )
    writeFileSync(filePath, original)
    const context = {
      transport: 'web' as const,
      senderId: 30,
      meta: { url: '/docs/?path=' + encodeURIComponent(filePath) },
    }

    await core.invoke(API_METHODS.docsConsumePendingOpen, undefined, context)
    await core.invoke(API_METHODS.docsSetPassword, [filePath, 'disk-password'], context)
    await expect(
      core.invoke(API_METHODS.docsSave, [filePath, original, false], context),
    ).resolves.toMatchObject({ ok: true, passwordIntentPending: false })
    const encryptedOnDisk = readFileSync(filePath)
    expect(isEncryptedDocx(encryptedOnDisk)).toBe(true)
    expect(await decryptDocx(encryptedOnDisk, 'disk-password')).toEqual(original)

    await core.invoke(API_METHODS.docsSetPassword, [filePath, 'next-save-password'], context)
    await expect(
      core.invoke(API_METHODS.docsWriteRecovery, [filePath, original], context),
    ).resolves.toEqual({ ok: true })
    const recoveryKey = createHash('sha1').update(filePath).digest('hex').slice(0, 16)
    const recoveryPath = join(dir, 'docs-autosave', recoveryKey + '.docx')
    const recoveryBytes = readFileSync(recoveryPath)
    expect(await decryptRecoveryCopy('web:30', filePath, recoveryBytes)).toEqual(original)

    await expect(
      core.invoke(API_METHODS.docsSave, [filePath, original, false], context),
    ).resolves.toMatchObject({ ok: true, passwordIntentPending: false })
    const reencrypted = readFileSync(filePath)
    expect(await decryptDocx(reencrypted, 'next-save-password')).toEqual(original)

    await core.invoke(API_METHODS.docsSetPassword, [filePath, null], context)
    await expect(
      core.invoke(API_METHODS.docsSave, [filePath, original, false], context),
    ).resolves.toMatchObject({ ok: true, passwordIntentPending: false })
    expect(isEncryptedDocx(readFileSync(filePath))).toBe(false)
  }, 30_000)

  it('opens and saves large DOCX media through the shared Node service', async () => {
    const { core } = createRuntime()
    const filePath = join(dir, 'large-media.docx')
    const image = Buffer.alloc(1_100_000, 7)
    const original = Buffer.from(
      await buildDocx({
        bodyXml: IMAGE_PARAGRAPH_XML,
        withImage: true,
        binaryParts: [
          {
            path: 'word/media/image2.png',
            base64: image.toString('base64'),
            extension: 'png',
            contentType: 'image/png',
          },
        ],
      }),
    )
    writeFileSync(filePath, original)
    const context = {
      transport: 'web' as const,
      senderId: 52,
      meta: { url: '/docs/?path=' + encodeURIComponent(filePath) },
    }

    const opened = (await core.invoke(API_METHODS.docsConsumePendingOpen, undefined, context)) as {
      dataUrl: string
    }
    const hash = createHash('sha256').update(original).digest('hex')
    const mediaUrl = `genoffice-docx-media://${hash}/word/media/image2.png`
    const servedBeforeSave = await readLazyMedia(mediaUrl)
    expect(servedBeforeSave && Buffer.from(servedBeforeSave.body)).toEqual(image)

    const slimDocx = Buffer.from(opened.dataUrl.slice(opened.dataUrl.indexOf(',') + 1), 'base64')
    await expect(
      core.invoke(API_METHODS.docsSave, [filePath, slimDocx, false], context),
    ).resolves.toMatchObject({ ok: true })

    const servedAfterSave = await readLazyMedia(mediaUrl)
    expect(servedAfterSave && Buffer.from(servedAfterSave.body)).toEqual(image)
  }, 30_000)

  it('keeps editor sessions isolated when two adapters reuse the same renderer id', async () => {
    const { core } = createRuntime({ canDocsWritePath: (senderId) => senderId === 7 })
    const webPath = join(dir, 'web.docx')
    const electronPath = join(dir, 'electron.docx')
    writeFileSync(webPath, 'web original')
    writeFileSync(electronPath, 'electron original')
    const webContext = {
      transport: 'web' as const,
      senderId: 7,
      meta: { url: '/docs/?path=' + encodeURIComponent(webPath) },
    }
    const electronContext = {
      transport: 'electron' as const,
      senderId: 7,
      meta: { url: '/docs/?path=' + encodeURIComponent(electronPath) },
    }

    await expect(
      core.invoke(API_METHODS.docsConsumePendingOpen, undefined, webContext),
    ).resolves.toMatchObject({ path: webPath })
    await expect(
      core.invoke(API_METHODS.docsConsumePendingOpen, undefined, electronContext),
    ).resolves.toMatchObject({ path: electronPath })

    await expect(
      core.invoke(API_METHODS.docsSave, [webPath, Buffer.from('web saved'), false], webContext),
    ).resolves.toMatchObject({ ok: true })
    await expect(
      core.invoke(
        API_METHODS.docsSave,
        [electronPath, Buffer.from('electron saved'), false],
        electronContext,
      ),
    ).resolves.toMatchObject({ ok: true })
    expect(readFileSync(webPath, 'utf8')).toBe('web saved')
    expect(readFileSync(electronPath, 'utf8')).toBe('electron saved')
  })

  it('keeps one-shot editor startup state isolated between adapters', async () => {
    const { core } = createRuntime()
    const webContext = {
      transport: 'web' as const,
      senderId: 23,
      meta: { url: '/sheets/?new=1' },
    }
    const electronContext = {
      transport: 'electron' as const,
      senderId: 23,
      meta: { url: 'genoffice-app://sheets/index.html?new=1' },
    }

    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, webContext)).toBe(true)
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, webContext)).toBe(false)
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, electronContext)).toBe(
      true,
    )
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, electronContext)).toBe(
      false,
    )

    const webSlidesContext = {
      transport: 'web' as const,
      senderId: 24,
      meta: { url: '/slides/?new=1' },
    }
    const electronSlidesContext = {
      transport: 'electron' as const,
      senderId: 24,
      meta: { url: 'genoffice-app://slides/index.html?new=1' },
    }
    await expect(
      core.invoke('slides:consume-pending-open', 1280, webSlidesContext),
    ).resolves.toMatchObject({ slides: expect.any(Array) })
    await expect(
      core.invoke('slides:consume-pending-open', 1280, electronSlidesContext),
    ).resolves.toMatchObject({ slides: expect.any(Array) })
  })

  it('consumes legacy desktop queues when startup flags are already present in the URL', async () => {
    const pendingDocs = new Set([25])
    let pendingSheets = true
    const { core } = createRuntime({
      consumeDocsNewBlank: (senderId) => {
        pendingDocs.delete(senderId)
        return false
      },
      consumeSheetsNewBlank: () => {
        pendingSheets = false
        return false
      },
    })
    const docsContext = {
      transport: 'electron' as const,
      senderId: 25,
      meta: { url: 'genoffice-app://docs/index.html?new=1' },
    }
    const sheetsContext = {
      transport: 'electron' as const,
      senderId: 26,
      meta: { url: 'genoffice-app://sheets/index.html?new=1' },
    }

    expect(await core.invoke(API_METHODS.docsConsumeNewBlank, undefined, docsContext)).toBe(true)
    expect(await core.invoke(API_METHODS.docsConsumeNewBlank, undefined, docsContext)).toBe(false)
    expect(pendingDocs.size).toBe(0)
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, sheetsContext)).toBe(
      true,
    )
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, sheetsContext)).toBe(
      false,
    )
    expect(pendingSheets).toBe(false)
  })

  it('consumes launch flags once and reports runtime capabilities', async () => {
    const { core } = createRuntime()
    const docsContext = {
      transport: 'web' as const,
      senderId: 10,
      meta: { url: '/docs/?new=1' },
    }
    const sheetsContext = {
      transport: 'web' as const,
      senderId: 11,
      meta: { url: '/sheets/?new=1' },
    }

    expect(await core.invoke(API_METHODS.docsConsumeNewBlank, undefined, docsContext)).toBe(true)
    expect(await core.invoke(API_METHODS.docsConsumeNewBlank, undefined, docsContext)).toBe(false)
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, sheetsContext)).toBe(
      true,
    )
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, sheetsContext)).toBe(
      false,
    )
    expect(await core.invoke(API_METHODS.userDisplayName)).toBe('Test Author')
    expect(await core.invoke(API_METHODS.windowsDetachedCount)).toBe(0)
    expect(await core.invoke(API_METHODS.slidesClipboardProbe)).toBe(false)
    expect(
      await core.invoke(API_METHODS.slidesGetThemeColors, undefined, {
        transport: 'web',
        senderId: 12,
        meta: { url: '/slides/' },
      }),
    ).toBeNull()
  })

  it('checks the Electron sender before returning the shared display name', async () => {
    const { core } = createRuntime({ isTrustedSheetsRenderer: (senderId) => senderId === 7 })

    await expect(
      core.invoke(API_METHODS.userDisplayName, undefined, {
        transport: 'electron',
        senderId: 8,
      }),
    ).rejects.toThrow('Untrusted IPC sender.')
    await expect(
      core.invoke(API_METHODS.userDisplayName, undefined, {
        transport: 'electron',
        senderId: 7,
      }),
    ).resolves.toBe('Test Author')
  })

  it('shares Docs password intents with the Electron handlers and enforces write authorization', async () => {
    const filePath = join(dir, 'password.docx')
    const otherPath = join(dir, 'other.docx')
    const { core } = createRuntime({
      canDocsWritePath: (senderId, path) => senderId === 41 && path === filePath,
    })
    const context = { transport: 'electron' as const, senderId: 41 }
    rememberDocPassword(41, filePath, 'disk-password')
    markDiskEncrypted(41, filePath, true)
    setDocPassword(41, filePath, 'first-intent')
    const cutoff = currentDocPasswordIntentRevision()

    await expect(
      core.invoke(API_METHODS.docsPasswordIntentRevision, undefined, context),
    ).resolves.toBe(cutoff)
    await expect(
      core.invoke(API_METHODS.docsSetPassword, [otherPath, 'rejected'], context),
    ).resolves.toEqual({ ok: false })
    await expect(
      core.invoke(API_METHODS.docsDiscardPasswordIntents, cutoff, context),
    ).resolves.toEqual({ ok: true })
    expect(snapshotDocPassword(41, filePath).password).toBe('disk-password')

    await expect(
      core.invoke(API_METHODS.docsSetPassword, [filePath, 'second-intent'], context),
    ).resolves.toEqual({ ok: true })
    const newerRevision = currentDocPasswordIntentRevision()
    expect(newerRevision).toBeGreaterThan(cutoff)
    await expect(
      core.invoke(API_METHODS.docsPasswordIntentRevision, undefined, context),
    ).resolves.toBe(newerRevision)
    await expect(
      core.invoke(API_METHODS.docsDiscardPasswordIntents, cutoff, context),
    ).resolves.toEqual({ ok: true })
    expect(docPasswordFor(41, filePath)).toBe('disk-password')
    expect(snapshotDocPassword(41, filePath).password).toBe('second-intent')
  })

  it('serves the bounded Docs font metadata methods from the shared service', async () => {
    const { core } = createRuntime({ systemLocale: () => 'fr-FR' })
    expect(await core.invoke(API_METHODS.docsFontMetrics, 42)).toBeNull()
    expect(await core.invoke(API_METHODS.docsFontAliases, null)).toEqual({})
    expect(await core.invoke(API_METHODS.docsFontAliases, ['A'.repeat(257), 42, ''])).toEqual({})
    expect(
      await core.invoke(API_METHODS.docsSystemLocale, undefined, {
        transport: 'electron',
        senderId: 4,
      }),
    ).toBe('fr-FR')
    expect(typeof (await core.invoke(API_METHODS.docsSystemLocale))).toBe('string')
  })

  it('manages saved Docs themes through the shared runtime and transport dialog', async () => {
    const { core } = createRuntime()
    const path = join(dir, 'Themes', 'Ocean.thmx')
    const context = {
      transport: 'web' as const,
      dialog: {
        showOpenDialog: async () => ({ canceled: false, filePaths: [path] }),
        showSaveDialog: async () => ({ canceled: false, filePath: path }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }

    await expect(
      core.invoke(API_METHODS.docsSaveTheme, ['Ocean', OFFICE_THEME_XML], context),
    ).resolves.toMatchObject({ ok: true, path })
    await expect(core.invoke(API_METHODS.docsListThemes, undefined, context)).resolves.toEqual([
      { name: 'Ocean.thmx', xml: expect.stringContaining('<a:theme') },
    ])
    await expect(core.invoke(API_METHODS.docsPickTheme, undefined, context)).resolves.toMatchObject(
      {
        name: 'Ocean.thmx',
        xml: expect.stringContaining('<a:theme'),
      },
    )
    await expect(core.invoke(API_METHODS.docsDeleteTheme, 'Ocean.thmx', context)).resolves.toBe(
      true,
    )
    await expect(core.invoke(API_METHODS.docsListThemes, undefined, context)).resolves.toEqual([])
  })

  it('persists sanitized Docs keyboard overrides through the shared runtime', async () => {
    const { core } = createRuntime()
    const events: Array<[string, unknown]> = []
    const context = {
      transport: 'web' as const,
      broadcast: (channel: string, value: unknown) => events.push([channel, value]),
    }
    const overrides = await core.invoke(
      API_METHODS.docsSetKeyOverrides,
      {
        bold: ['Ctrl+B', 'not-a-key'],
        'bad id!': ['Ctrl+X'],
      },
      context,
    )

    expect(overrides).toEqual({ bold: ['Ctrl+B'] })
    expect(events).toEqual([['docs:key-overrides-changed', { bold: ['Ctrl+B'] }]])
    await expect(core.invoke(API_METHODS.docsKeyOverrides, undefined, context)).resolves.toEqual({
      bold: ['Ctrl+B'],
    })
  })

  it('lists Docs templates and their bounded preview through the shared runtime', async () => {
    const { core } = createRuntime()
    const templatesDir = join(dir, 'Templates')
    mkdirSync(templatesDir, { recursive: true })
    writeFileSync(
      join(templatesDir, 'Blank.docx'),
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>Template</w:t></w:r></w:p>' }),
    )

    await expect(core.invoke(API_METHODS.docsListTemplates)).resolves.toEqual([
      { name: 'Blank.docx' },
    ])
  })

  it('renames the open Docs file through the shared runtime', async () => {
    const { core, library } = createRuntime()
    const oldPath = join(dir, 'Draft.docx')
    const newPath = join(dir, 'Final.docx')
    writeFileSync(oldPath, await buildDocx({ bodyXml: '<w:p><w:r><w:t>Draft</w:t></w:r></w:p>' }))
    const context = { transport: 'web' as const, senderId: 88, meta: { url: '/docs/' } }

    await expect(core.invoke(API_METHODS.docsOpenPath, oldPath, context)).resolves.toMatchObject({
      path: oldPath,
    })
    await expect(core.invoke(API_METHODS.docsRenameDoc, 'Final', context)).resolves.toEqual({
      ok: true,
      path: newPath,
    })
    await expect(core.invoke(API_METHODS.docsFileInfo, undefined, context)).resolves.toMatchObject({
      path: newPath,
    })
    expect(existsSync(oldPath)).toBe(false)
    expect(existsSync(newPath)).toBe(true)
    expect(library.readRecentFiles()).toContain(newPath)
  })

  it('renames the open Slides file through the shared runtime', async () => {
    const { core, library } = createRuntime()
    const context = { transport: 'web' as const, senderId: 89, meta: { url: '/slides/?new=1' } }
    await core.invoke('slides:consume-pending-open', 1280, context)
    const saved = (await core.invoke('slides:save', undefined, context)) as { path: string }
    const newPath = join(dir, 'documents', 'Renamed.pptx')

    await expect(core.invoke(API_METHODS.slidesRenameFile, 'Renamed', context)).resolves.toEqual({
      ok: true,
      path: newPath,
    })
    expect(existsSync(saved.path)).toBe(false)
    expect(existsSync(newPath)).toBe(true)
    expect(library.readRecentFiles()).toContain(newPath)
  })

  it('saves an Electron owned Slides session through the shared runtime', async () => {
    let sharedSession:
      | Parameters<
          NonNullable<Parameters<typeof registerEditorRuntimeServices>[1]['onSlidesSessionOpened']>
        >[1]
      | null = null
    const target = join(dir, 'documents', 'Untitled-Localized.pptx')
    const savedPaths: string[] = []
    const { core, library } = createRuntime({
      getSlidesSession: (context) => (context.transport === 'electron' ? sharedSession : undefined),
      onSlidesSessionOpened: (_context, session) => {
        sharedSession = session
      },
      slidesUntitledSavePath: (context) => (context.transport === 'electron' ? target : undefined),
      onSlidesSaved: (_context, path) => {
        savedPaths.push(path)
      },
    })
    const webContext = {
      transport: 'web' as const,
      senderId: 913,
      meta: { url: '/slides/?new=1' },
    }
    await core.invoke('slides:consume-pending-open', 1280, webContext)
    expect(sharedSession).not.toBeNull()

    const saved = (await core.invoke('slides:save', undefined, {
      transport: 'electron',
      senderId: 914,
      meta: { url: '/slides/' },
    })) as { ok: boolean; path: string }
    expect(saved).toEqual(expect.objectContaining({ ok: true, path: target }))
    expect(existsSync(target)).toBe(true)
    expect(savedPaths).toEqual([target])
    expect(library.readRecentFiles()).toContain(target)
  })

  it('saves Slides Save As through the core and Electron dialog adapter', async () => {
    let sharedSession:
      | Parameters<
          NonNullable<Parameters<typeof registerEditorRuntimeServices>[1]['onSlidesSessionOpened']>
        >[1]
      | null = null
    let suggestedPath = ''
    const target = join(dir, 'documents', 'Quarterly Review.pptx')
    const savedPaths: string[] = []
    const { core, library } = createRuntime({
      getSlidesSession: (context) => (context.transport === 'electron' ? sharedSession : undefined),
      onSlidesSessionOpened: (_context, session) => {
        sharedSession = session
      },
      slidesSaveAsPath: async (context, defaultPath) => {
        expect(context.transport).toBe('electron')
        suggestedPath = defaultPath
        return target
      },
      onSlidesSaved: (_context, path) => {
        savedPaths.push(path)
      },
    })
    const webContext = {
      transport: 'web' as const,
      senderId: 915,
      meta: { url: '/slides/?new=1' },
    }
    await core.invoke('slides:consume-pending-open', 1280, webContext)

    const saved = (await core.invoke('slides:save-as', 'Quarterly Review.pptx', {
      transport: 'electron',
      senderId: 916,
      meta: { url: '/slides/' },
    })) as { ok: boolean; path: string }
    expect(saved).toEqual(expect.objectContaining({ ok: true, path: target }))
    expect(suggestedPath).toBe('Quarterly Review.pptx')
    expect(existsSync(target)).toBe(true)
    expect(savedPaths).toEqual([target])
    expect(library.readRecentFiles()).toContain(target)
  })

  it('uses the transport dialog and respects cancellation for Web Slides Save As', async () => {
    const { core } = createRuntime()
    const context = {
      transport: 'web' as const,
      senderId: 917,
      meta: { url: '/slides/?new=1' },
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showMessageBox: async () => ({ response: 0 }),
        showSaveDialog: async (options: { defaultPath?: string }) => {
          expect(options.defaultPath).toBe(join(dir, 'documents', 'Web Draft.pptx'))
          return { canceled: true, filePath: join(dir, 'must-not-write.pptx') }
        },
      },
    }
    await core.invoke('slides:consume-pending-open', 1280, context)
    await expect(core.invoke('slides:save-as', 'Web Draft.pptx', context)).resolves.toEqual({
      ok: false,
    })
  })

  it('reads merge sources and writes merged documents through the shared runtime', async () => {
    const { core } = createRuntime()
    const sourcePath = join(dir, 'recipients.csv')
    const outputPath = join(dir, 'merged.docx')
    writeFileSync(sourcePath, 'Name,Email\nAda,ada@example.test\n')
    const context = {
      transport: 'web' as const,
      dialog: {
        showOpenDialog: async () => ({ canceled: false, filePaths: [sourcePath] }),
        showSaveDialog: async () => ({ canceled: false, filePath: outputPath }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }

    await expect(
      core.invoke(API_METHODS.docsMergeDataSource, undefined, context),
    ).resolves.toMatchObject({
      ok: true,
      source: {
        path: sourcePath,
        fields: ['Name', 'Email'],
        records: [{ Name: 'Ada', Email: 'ada@example.test' }],
      },
    })
    const document = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Mail merge</w:t></w:r></w:p>' })
    await expect(
      core.invoke(
        API_METHODS.docsMergeOutput,
        { mode: 'single', files: [{ name: 'Merged', data: document }] },
        context,
      ),
    ).resolves.toEqual({ ok: true, path: outputPath, count: 1 })
    expect(existsSync(outputPath)).toBe(true)
  })

  it('picks Docs images and reads linked local media through the shared runtime', async () => {
    const { core } = createRuntime()
    const linkedDocPath = join(dir, 'linked.docx')
    const imagePath = join(dir, 'picture.png')
    writeFileSync(
      linkedDocPath,
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>Linked source</w:t></w:r></w:p>' }),
    )
    writeFileSync(imagePath, Buffer.from([137, 80, 78, 71]))
    const context = {
      transport: 'web' as const,
      senderId: 91,
      meta: { url: '/docs/' },
      dialog: {
        showOpenDialog: async () => ({ canceled: false, filePaths: [imagePath] }),
        showSaveDialog: async () => ({ canceled: true }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }

    await expect(core.invoke(API_METHODS.docsPickImage, undefined, context)).resolves.toMatchObject(
      {
        mime: 'image/png',
        name: 'picture.png',
        path: imagePath,
        base64: Buffer.from([137, 80, 78, 71]).toString('base64'),
      },
    )
    await expect(
      core.invoke(API_METHODS.docsReadLinkSource, [linkedDocPath, 'document'], context),
    ).resolves.toMatchObject({ ok: true, kind: 'document', name: 'linked.docx' })
    await expect(
      core.invoke(API_METHODS.docsReadLinkSource, [imagePath, 'picture'], context),
    ).resolves.toMatchObject({ ok: true, kind: 'picture', mime: 'image/png' })
    await expect(
      core.invoke(
        API_METHODS.docsReadLinkSource,
        ['\\\\server\\share\\image.png', 'picture'],
        context,
      ),
    ).resolves.toEqual({ ok: false, reason: 'unsupported' })
  })

  it('registers Docs media AI helpers in the shared runtime', async () => {
    const { core } = createRuntime()
    await expect(
      core.invoke(API_METHODS.docsAnalyzeMedia, { mediaUrls: [], requirements: '' }),
    ).resolves.toMatchObject({ error: 'mediaUrls must not be empty' })
    await expect(core.invoke(API_METHODS.aiFetchImage, 'javascript:alert(1)')).resolves.toBeNull()
  })

  it('saves explicit Docs output paths only when the host authorizes them', async () => {
    const { core, library } = createRuntime({ canDocsSaveToPath: () => true })
    const filePath = join(dir, 'MCP output.docx')
    const bytes = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Saved by core</w:t></w:r></w:p>' })
    const context = { transport: 'electron' as const, senderId: 95 }

    await expect(
      core.invoke(API_METHODS.docsSaveTo, [filePath, bytes, false], context),
    ).resolves.toMatchObject({ ok: true, path: filePath })
    expect(existsSync(filePath)).toBe(true)
    expect(library.readRecentFiles()).toContain(filePath)

    await expect(
      core.invoke(API_METHODS.docsSaveTo, [filePath, bytes, false], context),
    ).resolves.toMatchObject({ ok: false, error: expect.stringContaining('already exists') })
    const { core: unauthorizedCore } = createRuntime()
    await expect(
      unauthorizedCore.invoke(
        API_METHODS.docsSaveTo,
        [join(dir, 'blocked.docx'), bytes, true],
        context,
      ),
    ).resolves.toEqual({ ok: false, error: 'save target was not authorized' })
  })

  it('edits, saves, and reopens a presentation through the shared runtime', async () => {
    const { core, library } = createRuntime()
    const context = {
      transport: 'web' as const,
      senderId: 20,
      meta: { url: '/slides/?new=1' },
    }

    const opened = (await core.invoke('slides:consume-pending-open', 1280, context)) as {
      slides: unknown[]
      path: string
    }
    expect(opened.path).toBe('')
    expect(opened.slides).toHaveLength(1)
    expect(await core.invoke('slides:get-layouts', undefined, context)).toMatchObject({
      size: { cx: expect.any(Number), cy: expect.any(Number) },
      layouts: expect.any(Array),
    })

    const edited = (await core.invoke(
      'slides:add-element',
      {
        slideIndex: 0,
        fitWidthPx: 1280,
        xPx: 96,
        yPx: 72,
        wPx: 768,
        hPx: 96,
        kind: 'textbox',
        text: 'shared runtime marker',
      },
      context,
    )) as { sourceId: string }
    expect(edited.sourceId).toMatch(/^sp/)

    const actionResult = (await core.invoke(
      API_METHODS.slidesSetActions,
      {
        slideIndex: 0,
        sourceId: edited.sourceId,
        click: { link: { kind: 'url', url: 'https://example.test/next' } },
      },
      context,
    )) as { sourceId: string }
    expect(actionResult.sourceId).toBeTruthy()
    await expect(
      core.invoke(API_METHODS.slidesGetActions, [0, actionResult.sourceId], context),
    ).resolves.toMatchObject({
      click: { link: { kind: 'url', url: 'https://example.test/next' } },
    })
    await expect(
      core.invoke(
        API_METHODS.slidesSetActions,
        {
          slideIndex: 0,
          sourceId: actionResult.sourceId,
          click: { link: { kind: 'url', url: 'javascript:alert(1)' } },
        },
        context,
      ),
    ).resolves.toBeNull()

    const equation = (await core.invoke(
      API_METHODS.slidesInsertEquation,
      {
        slideIndex: 0,
        fitWidthPx: 1280,
        xPx: 0,
        yPx: 0,
        wPx: 200,
        hPx: 80,
        latex: 'x^2',
      },
      context,
    )) as { sourceId: string }
    const equationId = equation.sourceId
    await expect(
      core.invoke(API_METHODS.slidesEquationLatex, [0, equationId, 0, 0], context),
    ).resolves.toBe('{x}^{2}')

    await core.invoke(
      API_METHODS.slidesApplyHeaderFooter,
      { footer: 'Shared footer', slideNum: true, fitWidthPx: 1280 },
      context,
    )
    await expect(core.invoke('slides:get-header-footer', 0, context)).resolves.toMatchObject({
      footer: 'Shared footer',
      slideNum: true,
    })

    const saved = (await core.invoke('slides:save', undefined, context)) as {
      ok: boolean
      path: string
    }
    expect(saved.ok).toBe(true)
    expect(library.readRecentFiles()).toContain(saved.path)

    const reopened = (await core.invoke('slides:open-path', [saved.path, 1280], {
      ...context,
      senderId: 21,
      meta: { url: '/slides/' },
    })) as {
      slides: Array<{
        nodes: Array<{ text?: { lines: Array<{ runs: Array<{ text: string }> }> } }>
      }>
    }
    const text = reopened.slides[0]?.nodes
      .flatMap((node) => node.text?.lines.flatMap((line) => line.runs.map((run) => run.text)) ?? [])
      .join('')
    expect(text).toContain('shared runtime marker')
  })

  it.each(['web', 'electron'] as const)('restores Slides changes and saves back to the original via %s', async (transport) => {
    const { core, slides } = createRuntime({canOpenSlidesPath: () => true})
    const original = { transport, senderId: 11, sessionId: 'original' }
    await core.invoke('slides:new-blank', 1280, original)
    const saved = await core.invoke('slides:save', undefined, original) as {path: string}
    const before = readFileSync(saved.path)
    await core.invoke('slides:add-slide', {sourceIndex: 0, fitWidthPx: 1280}, original)
    await slides.snapshot()
    const copy = join(dir,'slides-autosave',createHash('sha1').update(saved.path).digest('hex').slice(0,16)+'.pptx')
    expect(existsSync(copy)).toBe(true)
    expect(readFileSync(saved.path)).toEqual(before)
    expect(await core.invoke('slides:is-dirty', undefined, original)).toBe(true)
    const restored = {transport, senderId: 12, sessionId: 'restart', dialog: {
      showOpenDialog: async () => ({canceled: true,filePaths:[]}),
      showSaveDialog: async () => ({canceled:true}),
      showMessageBox: async () => ({response:0}),
    }}
    const reopened = await core.invoke('slides:open-path', [saved.path, 1280], restored)
    expect(reopened).toMatchObject({path:saved.path})
    expect(await core.invoke('slides:get-render-slides',undefined,restored)).toHaveLength(2)
    expect(await core.invoke('slides:is-dirty',undefined,restored)).toBe(true)
    expect(await core.invoke('slides:save',undefined,restored)).toMatchObject({ok:true,path:saved.path})
    expect(existsSync(copy)).toBe(false)
    expect(await core.invoke('slides:is-dirty',undefined,restored)).toBe(false)
    const fromDisk = await core.invoke('slides:open-path', [saved.path,1280], {...original, senderId:13,sessionId:'reopen'}) as {slides:unknown[]}
    expect(fromDisk.slides).toHaveLength(2)
  })

  it('converts an OTP from the Slides picker to a separate PPTX and preserves the source on save',async()=>{
    const {core} = createRuntime()
    const source = join(dir,'legacy.OTP')
    const zip = new JSZip()
    zip.file('content.xml', '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"><office:body><office:presentation><draw:page draw:name="one"/><draw:page draw:name="two"/></office:presentation></office:body></office:document-content>')
    const bytes=await zip.generateAsync({type:'nodebuffer'})
    writeFileSync(source,bytes)
    const target=join(dir,'converted.pptx')
    let accept=false
    const context = {transport:'web' as const,sessionId:'otp',dialog:{
      showOpenDialog: async (options?:ApiFileDialogOptions) => {
        expect(options?.filters?.[0]?.extensions).toContain('otp')
        return {canceled:false,filePaths:[source]}
      },
      showMessageBox: async()=>({response:accept?0:1}),
      showSaveDialog: async(options?:ApiFileDialogOptions)=>{
        expect(options?.defaultPath).toBe(join(dir,'legacy.pptx'))
        return {canceled:false,filePath:target}
      },
    }}
    expect(await core.invoke('slides:open',1280,context)).toBeNull()
    expect(existsSync(target)).toBe(false)
    accept=true
    expect(await core.invoke('slides:open',1280,context)).toMatchObject({path:target})
    expect(await core.invoke('slides:get-render-slides',undefined,context)).toHaveLength(2)
    expect(await core.invoke('slides:save',undefined,context)).toMatchObject({ok:true,path:target})
    expect(readFileSync(source)).toEqual(bytes)
  })

  it('opens Slides paths through the shared service with host authorization and file hooks', async () => {
    const seen: string[] = []
    const { core } = createRuntime({
      canOpenSlidesPath: (senderId, filePath) => {
        seen.push(`authorize:${senderId}`)
        return filePath.endsWith('.pptx')
      },
      prepareSlidesPath: async (_context, filePath) => {
        seen.push('prepare')
        return filePath
      },
      readSlidesOpenFile: async (_context, filePath) => {
        seen.push('read')
        return { bytes: new Uint8Array(readFileSync(filePath)) }
      },
    })
    const sourceContext = { transport: 'electron' as const, senderId: 91, meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, sourceContext)
    const saved = (await core.invoke('slides:save', undefined, sourceContext)) as {
      ok: boolean
      path: string
    }
    expect(saved.ok).toBe(true)
    const opened = await core.invoke(
      'slides:open-path',
      [saved.path, 1280],
      { transport: 'electron' as const, senderId: 92, meta: { url: '/slides/' } },
    )
    expect(opened).toMatchObject({ path: saved.path })
    expect(seen).toEqual(['authorize:92', 'prepare', 'read'])
  })

  it('rejects an unauthorized Slides path before host preparation', async () => {
    const seen: string[] = []
    const { core } = createRuntime({
      canOpenSlidesPath: () => false,
      prepareSlidesPath: async () => {
        seen.push('prepare')
        return null
      },
    })
    await expect(
      core.invoke(
        'slides:open-path',
        [join(dir, 'blocked.pptx'), 1280],
        { transport: 'electron' as const, senderId: 93, meta: { url: '/slides/' } },
      ),
    ).resolves.toBeNull()
    expect(seen).toEqual([])
  })

  it('opens the host-selected Slides file through the shared path pipeline', async () => {
    let pickedPath: string | null = null
    const { core } = createRuntime({ pickSlidesOpenPath: async () => pickedPath })
    const sourceContext = { transport: 'web' as const, sessionId: 'source', meta: { url: '/slides/' } }
    await core.invoke('slides:new-blank', 1280, sourceContext)
    const saved = (await core.invoke('slides:save', undefined, sourceContext)) as {
      ok: boolean
      path: string
    }
    expect(saved.ok).toBe(true)
    pickedPath = saved.path

    const opened = await core.invoke(
      'slides:open',
      1280,
      { transport: 'web' as const, sessionId: 'opened', meta: { url: '/slides/' } },
    )
    expect(opened).toMatchObject({ path: saved.path })
  })

  it('delegates shell-owned one-shot editor state through the shared runtime registry', async () => {
    const pendingDocs = new Set([31])
    let pendingSheets = true
    const pendingDocsAi = new Map([[31, { title: 'Draft' }]])
    const pendingDocsExport = new Map([[31, { path: '/tmp/docs.pdf', format: 'pdf' }]])
    const pendingSheetsExport = new Map([[31, '/tmp/sheets.pdf']])
    const pendingSlidesExport = new Map([[31, '/tmp/slides.pdf']])
    let detachedWindows = 2
    const { core } = createRuntime({
      consumeDocsNewBlank: (senderId) => {
        if (!pendingDocs.delete(senderId)) return false
        return true
      },
      consumeDocsAiContent: (senderId) => pendingDocsAi.get(senderId) ?? null,
      consumeDocsHeadlessExport: (senderId) => pendingDocsExport.get(senderId) ?? null,
      consumeSheetsNewBlank: () => {
        const pending = pendingSheets
        pendingSheets = false
        return pending
      },
      hasQueuedWorkbook: (senderId) => senderId === 31,
      consumeSheetsHeadlessExport: (senderId) => pendingSheetsExport.get(senderId) ?? null,
      isSheetsHeadlessExport: () => true,
      numberLocale: () => 'fr-FR',
      consumeSlidesHeadlessExport: (senderId) => pendingSlidesExport.get(senderId) ?? null,
      detachedWindowCount: () => detachedWindows,
    })
    const context = { transport: 'electron' as const, senderId: 31 }

    expect(await core.invoke(API_METHODS.docsConsumeNewBlank, undefined, context)).toBe(true)
    expect(await core.invoke(API_METHODS.docsConsumeNewBlank, undefined, context)).toBe(false)
    expect(await core.invoke(API_METHODS.docsConsumeAiDocContent, undefined, context)).toEqual({
      title: 'Draft',
    })
    expect(await core.invoke(API_METHODS.docsConsumeHeadlessExport, undefined, context)).toEqual({
      path: '/tmp/docs.pdf',
      format: 'pdf',
    })
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, context)).toBe(true)
    expect(await core.invoke(API_METHODS.sheetsConsumeNewBlank, undefined, context)).toBe(false)
    expect(await core.invoke(API_METHODS.sheetsHasQueuedWorkbook, undefined, context)).toBe(true)
    expect(await core.invoke(API_METHODS.sheetsConsumeHeadlessExport, undefined, context)).toBe(
      '/tmp/sheets.pdf',
    )
    expect(await core.invoke(API_METHODS.sheetsIsHeadlessExport, undefined, context)).toBe(true)
    expect(await core.invoke(API_METHODS.sheetsGetNumberLocale, undefined, context)).toBe('fr-FR')
    expect(await core.invoke(API_METHODS.slidesConsumeHeadlessExport, undefined, context)).toBe(
      '/tmp/slides.pdf',
    )
    expect(await core.invoke(API_METHODS.windowsDetachedCount, undefined, context)).toBe(2)

    const webContext = { transport: 'web' as const, senderId: 31 }
    expect(await core.invoke(API_METHODS.docsConsumeAiDocContent, undefined, webContext)).toBeNull()
    expect(
      await core.invoke(API_METHODS.docsConsumeHeadlessExport, undefined, webContext),
    ).toBeNull()
    expect(await core.invoke(API_METHODS.sheetsHasQueuedWorkbook, undefined, webContext)).toBe(
      false,
    )
    expect(await core.invoke(API_METHODS.sheetsIsHeadlessExport, undefined, webContext)).toBe(false)
    expect(
      typeof (await core.invoke(API_METHODS.sheetsGetNumberLocale, undefined, webContext)),
    ).toBe('string')
    expect(
      await core.invoke(API_METHODS.slidesConsumeHeadlessExport, undefined, webContext),
    ).toBeNull()
    detachedWindows = 0
    expect(await core.invoke(API_METHODS.windowsDetachedCount, undefined, webContext)).toBe(0)
  })
})
