import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { request as httpRequest } from 'node:http'
import { once } from 'node:events'
import { fileURLToPath } from 'node:url'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { API_METHODS } from '@genoffice/api-contract'
import { createWebBackend, handleHttpApi, startBackendHttpServer } from '../src/index'
import {
  createBackendCore,
  createLibraryStore,
  registerEditorRuntimeServices,
} from '@genoffice/backend-core'
import { forgetLazyMediaOwner, openLazyDocx } from '@genoffice/backend-core/docx-lazy-media'
import { buildDocx, IMAGE_PARAGRAPH_XML } from '../../docx-engine/tests/helpers/build-docx'
import { startStandaloneWebServer } from '../src/standalone'
import { WebSocket } from 'ws'
import { decodeFrame, encodeFrame } from '@genoffice/api-contract/serialize'
import { registerPdfRuntimeService } from '@genoffice/backend-core/pdf/runtime-service'
import { DEFAULT_PRINT_LAYOUT } from '@genoffice/backend-core/pdf/shared/print-layout'
import { PDFDocument } from 'pdf-lib'
import { createBrowserWorkbookPdfWindow } from '../src/browser-print'

let dir: string

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'adapter-web-'))
})
afterEach(() => {
  rmSync(dir, { recursive: true, force: true })
})

function core() {
  const settingsPath = join(dir, 'settings.json')
  const note = join(dir, 'note.txt')
  writeFileSync(note, 'alpha beta')
  return createBackendCore({
    settingsPath,
    knowledgeBase: {
      starredPaths: () => [note],
      search: () => [{ path: note, name: 'note.txt', ext: 'txt', snippetText: 'alpha' }],
    },
  })
}

describe('Web adapter', () => {
  it('restricts device uploads to the active file picker and downloads to the workspace', async () => {
    const backend = core()
    backend.register('home:browse', async (_, ctx) => {
      await ctx.dialog?.showOpenDialog({ filters: [{ name: 'Markdown', extensions: ['md'] }] })
    })
    const root = join(dir, 'workspace')
    const host = await startStandaloneWebServer({
      core: backend, staticRoots: { home: dir }, preloadsDir: dir, fileRoots: () => [root],
    })
    const origin = new URL(host.url).origin
    const auth = { Authorization: 'Bearer ' + host.token }
    const ws = new WebSocket(origin.replace('http:', 'ws:') + '/home/', { headers: auth })
    try {
      await once(ws, 'open')
      ws.send(encodeFrame({ t: 'invoke', id: 1, channel: 'home:browse', args: [] }))
      const [data] = await once(ws, 'message')
      const { args: [dialog] } = JSON.parse(data.toString())
      const upload = (name: string) => fetch(origin + '/__files?name=' + encodeURIComponent(name), {
        method: 'POST', body: 'sample', headers: { ...auth, 'X-GenOffice-Picker': dialog.options.picker },
      })
      expect((await upload('../outside.md')).status).toBe(400)
      expect((await upload('wrong.pdf')).status).toBe(415)
      expect((await upload('doc.md')).status).toBe(201)
      ws.send(encodeFrame({ t: 'dialog-response', id: dialog.id, result: { canceled: true } }))
      await once(ws, 'message')
      expect((await upload('late.md')).status).toBe(403)
      const target = origin + '/__files?path='
      const file = target + encodeURIComponent(join(root, 'doc.md'))
      expect((await fetch(file)).status).toBe(401)
      expect(await (await fetch(file, { headers: auth })).text()).toBe('sample')
      expect((await fetch(target + encodeURIComponent(join(dir, 'note.txt')), { headers: auth })).status).toBe(404)
    } finally {
      ws.terminate()
      await host.close()
    }
  })
  it('cancels a background conversion when its HTTP client disconnects', async () => {
    const client = new AbortController()
    let finished!: () => void
    const released = new Promise<void>((resolve) => { finished = resolve })
    const backend = createBackendCore({
      conversion: {
        runner: { run: async () => { throw new Error('Unexpected desktop CLI export') } },
        exportDocument: async (_editor, _input, _output, signal) => {
          if (!signal) throw new Error('Missing HTTP lifetime')
          const canceled = once(signal, 'abort')
          client.abort()
          await canceled
          finished()
          signal.throwIfAborted()
        },
      },
    })
    const host = await startBackendHttpServer(backend)
    try {
      await expect(fetch(host.url + '/api/convert?name=example.md&to=pdf', {
        method: 'POST',
        headers: { Authorization: 'Bearer ' + host.token },
        body: '# Example',
        signal: client.signal,
      })).rejects.toMatchObject({ name: 'AbortError' })
      await released
    } finally {
      await host.close()
    }
  })

  it('binds an export job to one editor connection and releases it on cancellation', async () => {
    const backend = core()
    backend.register('slides:consume-headless-export', (_, ctx) => ctx.headlessExport?.takeOutputPath() ?? null)
    const input = join(dir, 'object.pptx')
    const output = join(dir, 'object.pdf')
    const parent = new AbortController()
    const host = await startStandaloneWebServer({
      core: backend,
      staticRoots: { slides: dir },
      preloadsDir: dir,
      renderHeadlessExport: async ({ url, cookie, completion }) => {
        const target = new URL(url)
        target.protocol = 'ws:'
        const connect = (pathname: string) => {
          target.pathname = pathname
          return new WebSocket(target, { headers: { Cookie: cookie.name + '=' + cookie.value } })
        }
        expect((await once(connect('/docs/'), 'close'))[0]).toBe(1008)
        const ws = connect('/slides/')
        await once(ws, 'open')
        expect((await once(connect('/slides/'), 'close'))[0]).toBe(1008)
        for (const [id, expected] of [output, null].entries()) {
          ws.send(encodeFrame({ t: 'invoke', id, channel: 'slides:consume-headless-export', args: [] }))
          const [data] = await once(ws, 'message')
          expect(decodeFrame(data.toString())).toMatchObject({ t: 'reply', id, ok: true, value: expected })
        }
        const disconnected = once(ws, 'close')
        parent.abort(new Error('Preview canceled'))
        await disconnected
        await completion
      },
    })
    try {
      await expect(host.exportDocument('slides', input, output, parent.signal)).rejects.toThrow('Preview canceled')
    } finally {
      await host.close()
    }
  })

  it('renders workbook HTML to PDF in the pure Node browser adapter', async () => {
    const window = await createBrowserWorkbookPdfWindow()
    try {
      await window.loadHtml('<html><body><h1>Shared workbook print</h1></body></html>')
      const bytes = await window.printToPDF({
        landscape: false,
        pageSize: 'A4',
        margins: { top: 0.5, bottom: 0.5, left: 0.5, right: 0.5 },
        scale: 1,
        preferCSSPageSize: true,
        printBackground: true,
      })
      expect(bytes.subarray(0, 4).toString()).toBe('%PDF')
      expect((await PDFDocument.load(bytes)).getPageCount()).toBe(1)
    } finally {
      await window.destroy()
    }
  })

  it('routes JSON RPC requests into backend-core', async () => {
    const adapter = createWebBackend(core())
    const result = await handleHttpApi(
      adapter,
      'POST',
      '/api/rpc',
      Buffer.from(JSON.stringify({ method: API_METHODS.settingsWrite, params: { theme: 'dark' } })),
    )
    expect(result.status).toBe(200)
    expect(JSON.parse(String(result.body))).toEqual({
      ok: true,
      result: { theme: 'dark' },
    })

    const kb = await handleHttpApi(
      adapter,
      'POST',
      '/api/rpc',
      Buffer.from(JSON.stringify({ method: API_METHODS.kbSearch, params: { q: 'alpha' } })),
    )
    expect(JSON.parse(String(kb.body))).toMatchObject({
      ok: true,
      result: [{ path: join(dir, 'note.txt') }],
    })
  })

  it('maps ApiError codes onto HTTP statuses', async () => {
    const adapter = createWebBackend(core())
    const denied = await handleHttpApi(
      adapter,
      'POST',
      '/api/rpc',
      Buffer.from(JSON.stringify({ method: API_METHODS.kbRead, params: { path: '/outside' } })),
    )
    expect(denied.status).toBe(403)
    expect(JSON.parse(String(denied.body))).toMatchObject({
      ok: false,
      error: { code: 'permission-denied' },
    })

    const missing = await handleHttpApi(
      adapter,
      'POST',
      '/api/rpc',
      Buffer.from(JSON.stringify({ method: 'no:such-method' })),
    )
    expect(missing.status).toBe(404)
  })

  it('runs a standalone HTTP server with token auth and no Electron', async () => {
    const handle = await startBackendHttpServer(core(), { token: 'sekret' })
    try {
      const health = await fetch(`${handle.url}/health`)
      expect(health.status).toBe(200)
      expect(await health.json()).toMatchObject({ status: 'ok' })

      const unauthorized = await fetch(`${handle.url}/api/rpc`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ method: API_METHODS.settingsRead }),
      })
      expect(unauthorized.status).toBe(401)

      const authorized = await fetch(`${handle.url}/api/rpc`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: 'Bearer sekret',
        },
        body: JSON.stringify({ method: API_METHODS.settingsWrite, params: { lang: 'en' } }),
      })
      expect(authorized.status).toBe(200)
      expect(await authorized.json()).toEqual({ ok: true, result: { lang: 'en' } })
    } finally {
      await handle.close()
    }
  })

  it('binds broadly while restricting requests to the configured public host', async () => {
    const handle = await startStandaloneWebServer({
      core: core(),
      staticRoots: {},
      preloadsDir: dir,
      host: 'office.example.test',
      listenHost: '0.0.0.0',
      port: 0,
      publicPort: 8080,
      token: 'public-host-token',
    })
    try {
      const requestWithHost = (host: string, origin: string) => new Promise<number>((resolve, reject) => {
        const request = httpRequest(new URL(handle.localUrl + '/health'), {
          headers: { host, origin },
        }, (response) => {
          response.resume()
          resolve(response.statusCode ?? 0)
        })
        request.once('error', reject)
        request.end()
      })
      await expect(requestWithHost('office.example.test:8080', 'http://office.example.test:8080'))
        .resolves.toBe(200)
      await expect(requestWithHost('attacker.example.test:8080', 'http://attacker.example.test:8080'))
        .resolves.toBe(403)
      expect((await fetch(handle.localUrl + '/health')).status).toBe(200)
      expect(handle.url).toBe('http://office.example.test:8080')
    } finally {
      await handle.close()
    }
  })

  it('releases PDF state on HTTP session deletion and server shutdown', async () => {
    const backend = core()
    const pdf = registerPdfRuntimeService(backend, {
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      defaultZoom: () => 'fit-width',
    })
    const handle = await startBackendHttpServer(backend)
    const context = { transport: 'http' as const, sessionId: 'pdf-client' }
    const headers = {
      Authorization: 'Bearer ' + handle.token,
      'X-GenOffice-Session-ID': context.sessionId,
    }
    const invoke = async (method: string, params?: unknown) => {
      const response = await fetch(handle.url + '/api/rpc', {
        method: 'POST',
        headers,
        body: encodeFrame({ method, params }),
      })
      expect(response.status).toBe(200)
      return decodeFrame<{ result: unknown }>(await response.text()).result
    }
    try {
      const source = join(dir, 'original.pdf')
      writeFileSync(source, await (await PDFDocument.create()).save())
      pdf.track(context, source)
      expect(await invoke('pdf:consume-pending')).toBe(source)
      await invoke('pdf:dirty-changed', true)
      expect(pdf.isDirty(context)).toBe(true)
      const closed = await fetch(handle.url + '/api/session', { method: 'DELETE', headers })
      expect(closed.status).toBe(204)
      expect(pdf.canRead(context, source)).toBe(false)
      expect(pdf.isDirty(context)).toBe(false)
      expect(await invoke('pdf:consume-pending')).toBeNull()
      await invoke('pdf:dirty-changed', true)
      expect(pdf.isDirty(context)).toBe(true)
    } finally {
      await handle.close()
    }
    expect(pdf.isDirty(context)).toBe(false)
  })

  it('keeps HTTP Slides sessions stable and isolated by session header', async () => {
    const backend = core()
    const settingsPath = join(dir, 'settings.json')
    registerEditorRuntimeServices(backend, {
      library: createLibraryStore({
        recentPath: join(dir, 'recent.json'),
        starredPath: join(dir, 'starred.json'),
        settingsPath,
      }),
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: join(dir, 'xlsx-sidecar'),
      language: () => 'en',
    })
    const handle = await startBackendHttpServer(backend, { token: 'session-token' })
    const invoke = async (sessionId: string, method: string, params?: unknown) => {
      const response = await fetch(`${handle.url}/api/rpc`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: 'Bearer session-token',
          'X-GenOffice-Session-ID': sessionId,
        },
        body: encodeFrame({ method, params }),
      })
      return { status: response.status, body: await response.json() }
    }
    try {
      const opened = await invoke('client-one', 'slides:new-blank', 1280)
      expect(opened.status).toBe(200)
      expect(opened.body).toMatchObject({ ok: true, result: { slides: expect.any(Array) } })
      const edited = await invoke('client-one', 'slides:add-blank-slide', {
        sourceIndex: 0,
        fitWidthPx: 1280,
      })
      expect(edited.status).toBe(200)
      expect(edited.body).toMatchObject({
        ok: true,
        result: { order: expect.arrayContaining([expect.any(String), expect.any(String)]) },
      })
      await expect(invoke('client-two', 'slides:get-render-slides')).resolves.toEqual({
        status: 200,
        body: { ok: true, result: [] },
      })
      const docx = await buildDocx({ bodyXml: '<w:p><w:r><w:t>From HTTP</w:t></w:r></w:p>' })
      const view = Buffer.concat([Buffer.from([1, 2]), docx, Buffer.from([3])]).subarray(2, -1)
      const saved = await invoke('docs-client', 'docs:save-new', ['FromHTTP.docx', view])
      expect(saved.body).toMatchObject({ ok: true, result: { ok: true, path: join(dir, 'FromHTTP.docx') } })
      expect(readFileSync(join(dir, 'FromHTTP.docx'))).toEqual(Buffer.from(docx))
      const close = (sessionId: string) => fetch(handle.url + '/api/session', {
        method: 'DELETE',
        headers: { Authorization: 'Bearer session-token', 'X-GenOffice-Session-ID': sessionId },
      })
      expect((await close('bad id')).status).toBe(400)
      expect((await close('client-two')).status).toBe(204)
      expect((await invoke('client-one', 'slides:get-render-slides')).body).toMatchObject({
        result: [expect.any(Object), expect.any(Object)],
      })
      expect((await close('client-one')).status).toBe(204)
      expect((await invoke('client-one', 'slides:get-render-slides')).body).toEqual({ ok: true, result: [] })
    } finally {
      await handle.close()
    }
  })

  it('forwards standalone HTTP session headers into shared Slides sessions', async () => {
    const backend = core()
    registerEditorRuntimeServices(backend, {
      library: createLibraryStore({
        recentPath: join(dir, 'standalone-recent.json'),
        starredPath: join(dir, 'standalone-starred.json'),
        settingsPath: join(dir, 'standalone-settings.json'),
      }),
      userDataDir: dir,
      defaultSaveDir: () => join(dir, 'documents'),
      authorName: () => 'Test Author',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: join(dir, 'standalone-xlsx-sidecar'),
      language: () => 'en',
    })
    const handle = await startStandaloneWebServer({
      core: backend,
      staticRoots: {},
      preloadsDir: dir,
      host: '127.0.0.1',
      port: 0,
      token: 'standalone-session-token',
    })
    const invoke = async (sessionId: string, method: string, params?: unknown) => {
      const response = await fetch(`${handle.url}/api/rpc?token=${handle.token}`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-GenOffice-Session-ID': sessionId,
        },
        body: JSON.stringify({ method, params }),
      })
      return { status: response.status, body: await response.json() }
    }
    try {
      await expect(invoke('standalone-client', 'slides:new-blank', 1280)).resolves.toMatchObject({
        status: 200,
        body: { ok: true, result: { slides: expect.any(Array) } },
      })
      await expect(
        invoke('standalone-client', 'slides:add-blank-slide', { sourceIndex: 0, fitWidthPx: 1280 }),
      ).resolves.toMatchObject({
        status: 200,
        body: {
          ok: true,
          result: { order: expect.arrayContaining([expect.any(String), expect.any(String)]) },
        },
      })
      await expect(invoke('standalone-client', 'slides:get-render-slides')).resolves.toMatchObject({
        status: 200,
        body: {
          ok: true,
          result: expect.arrayContaining([expect.any(Object), expect.any(Object)]),
        },
      })
      await expect(
        invoke('other-standalone-client', 'slides:get-render-slides'),
      ).resolves.toMatchObject({ status: 200, body: { ok: true, result: [] } })
    } finally {
      await handle.close()
    }
  })

  it('serves lazy DOCX media through the token-protected standalone host', async () => {
    const filePath = join(dir, 'large-media.docx')
    const image = Buffer.alloc(1_100_000, 9)
    const docx = Buffer.from(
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
    writeFileSync(filePath, docx)
    const owner = 'standalone-media-test'
    const lazy = await openLazyDocx(filePath, owner)
    expect(lazy).not.toBeNull()

    const handle = await startStandaloneWebServer({
      core: core(),
      staticRoots: {},
      preloadsDir: dir,
      token: 'sekret',
    })
    try {
      const response = await fetch(
        `${handle.url}/__media://${lazy!.hash}/word/media/image2.png?token=sekret`,
      )
      expect(response.status).toBe(200)
      expect(Buffer.from(await response.arrayBuffer())).toEqual(image)
    } finally {
      await handle.close()
      forgetLazyMediaOwner(owner)
    }
  })

  it('round-trips Docs bookmark claims between standalone WebSocket sessions', async () => {
    const backend = core()
    const path = join(dir, 'linked.docx')
    writeFileSync(path, await buildDocx({ bodyXml: '<w:p/>' }))
    const runtime = registerEditorRuntimeServices(backend, {
      library: createLibraryStore({
        recentPath: join(dir, 'recent.json'),
        starredPath: join(dir, 'starred.json'),
        settingsPath: join(dir, 'settings.json'),
      }),
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: join(dir, 'sidecar'),
      language: () => 'en',
    })
    const handle = await startStandaloneWebServer({
      core: backend,
      staticRoots: {},
      preloadsDir: dir,
      host: '127.0.0.1',
      port: 0,
      token: 'link-test',
    })
    const sockets: WebSocket[] = []
    const connect = async () => {
      const ws = new WebSocket(
        'ws://127.0.0.1:' +
          handle.port +
          '/docs/?path=' +
          encodeURIComponent(path) +
          '&token=link-test',
      )
      sockets.push(ws)
      await new Promise<void>((resolve, reject) => {
        ws.once('open', resolve)
        ws.once('error', reject)
      })
      let nextId = 0
      const pending = new Map<
        number,
        { resolve: (value: unknown) => void; reject: (reason: Error) => void }
      >()
      ws.on('message', (data) => {
        const frame = decodeFrame<Record<string, unknown>>(data.toString())
        if (frame.t !== 'reply') return
        const waiter = pending.get(Number(frame.id))
        pending.delete(Number(frame.id))
        if (frame.ok) waiter?.resolve(frame.value)
        else waiter?.reject(new Error(String(frame.error)))
      })
      return {
        ws,
        invoke: (channel: string, ...args: unknown[]) =>
          new Promise<unknown>((resolve, reject) => {
            const id = ++nextId
            const timer = setTimeout(() => {
              pending.delete(id)
              reject(new Error('Link RPC timed out: ' + channel))
            }, 5000)
            pending.set(id, {
              resolve: (value) => {
                clearTimeout(timer)
                resolve(value)
              },
              reject: (error) => {
                clearTimeout(timer)
                reject(error)
              },
            })
            ws.send(encodeFrame({ t: 'invoke', id, channel, args }))
          }),
      }
    }
    try {
      const source = await connect()
      const target = await connect()
      await source.invoke('docs:open-path', path)
      await source.invoke(API_METHODS.docsLinkSourceOffer, 'copy-token')
      source.ws.on('message', (data) => {
        const frame = decodeFrame<{ t: string; channel?: string; args?: unknown[] }>(
          data.toString(),
        )
        if (frame.t === 'event' && frame.channel === 'docs:link-source-mark') {
          void source.invoke(API_METHODS.docsLinkSourceMarked, frame.args?.[0], 'live-bookmark')
        }
      })
      await expect(
        target.invoke(API_METHODS.docsLinkSourceClaim, 'copy-token', false),
      ).resolves.toEqual({ path })
      await expect(
        target.invoke(API_METHODS.docsLinkSourceClaim, 'copy-token', true),
      ).resolves.toEqual({ path, bookmark: 'live-bookmark' })
      await source.invoke(API_METHODS.docsLinkSourceOffer, null)
      await expect(
        target.invoke(API_METHODS.docsLinkSourceClaim, 'copy-token', false),
      ).resolves.toBeNull()
    } finally {
      for (const ws of sockets) ws.terminate()
      await handle.close()
      await runtime.close()
    }
  })

  it.each(['docx', 'pptx', 'xlsx', 'md', 'html'] as const)(
    'converts a PDF to %s through standalone Node WebSocket RPC',
    async (format) => {
      const source = new URL(
        '../../pdf2docx/tests/fixtures/invoice-text-merge.pdf',
        import.meta.url,
      )
      const sourcePath = fileURLToPath(source)
      const backend = core()
      registerPdfRuntimeService(backend, {
        userDataDir: dir,
        defaultSaveDir: () => dir,
        authorName: () => 'Test Author',
        defaultZoom: () => 'page',
      })
      const handle = await startStandaloneWebServer({
        core: backend,
        staticRoots: {},
        preloadsDir: dir,
        host: '127.0.0.1',
        port: 0,
        token: 'pdf-conversion-token',
      })
      const ws = new WebSocket(
        'ws://127.0.0.1:' +
          handle.port +
          '/pdf/?path=' +
          encodeURIComponent(sourcePath) +
          '&token=' +
          handle.token,
      )
      try {
        await new Promise<void>((resolve, reject) => {
          ws.once('open', resolve)
          ws.once('error', reject)
        })
        const reply = new Promise<Record<string, unknown>>((resolve, reject) => {
          const timer = setTimeout(() => reject(new Error('PDF conversion RPC timed out')), 30_000)
          ws.once('message', (data) => {
            clearTimeout(timer)
            resolve(decodeFrame<Record<string, unknown>>(data.toString()))
          })
        })
        ws.send(
          encodeFrame({
            t: 'invoke',
            id: 1,
            channel: 'pdf:convert-office-bytes',
            args: [{ path: sourcePath, format }],
          }),
        )
        const frame = await reply
        expect(frame).toMatchObject({ t: 'reply', id: 1, ok: true })
        const result = frame.value as { ok: boolean; format: string; bytes: Uint8Array }
        expect(result.ok).toBe(true)
        expect(result.format).toBe(format)
        if (format === 'docx' || format === 'pptx' || format === 'xlsx') {
          expect(Array.from(result.bytes.slice(0, 2))).toEqual([0x50, 0x4b])
        } else {
          const output = new TextDecoder().decode(result.bytes)
          expect(output).toContain('统一发票监制')
          if (format === 'html') expect(output).toContain('<!doctype html>')
        }
      } finally {
        ws.close()
        await handle.close()
      }
    },
  )

  it('imposes PDF print sheets through the standalone Node RPC and releases the granted output', async () => {
    const sourcePath = fileURLToPath(
      new URL('../../pdf2docx/tests/fixtures/invoice-text-merge.pdf', import.meta.url),
    )
    const backend = core()
    registerPdfRuntimeService(backend, {
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      defaultZoom: () => 'page',
    })
    const handle = await startStandaloneWebServer({
      core: backend,
      staticRoots: {},
      preloadsDir: dir,
      host: '127.0.0.1',
      port: 0,
      token: 'pdf-print-token',
    })
    const ws = new WebSocket(
      'ws://127.0.0.1:' +
        handle.port +
        '/pdf/?path=' +
        encodeURIComponent(sourcePath) +
        '&token=' +
        handle.token,
    )
    try {
      await new Promise<void>((resolve, reject) => {
        ws.once('open', resolve)
        ws.once('error', reject)
      })
      let id = 0
      const invoke = (channel: string, args: unknown): Promise<Record<string, unknown>> => {
        const requestId = ++id
        return new Promise((resolve, reject) => {
          const timer = setTimeout(() => reject(new Error('PDF print RPC timed out')), 10_000)
          const listener = (data: { toString(): string }): void => {
            const frame = decodeFrame<Record<string, unknown>>(data.toString())
            if (frame.id !== requestId) return
            clearTimeout(timer)
            ws.off('message', listener)
            resolve(frame)
          }
          ws.on('message', listener)
          ws.send(encodeFrame({ t: 'invoke', id: requestId, channel, args: [args] }))
        })
      }
      const imposedReply = await invoke('pdf:impose-print', {
        path: sourcePath,
        layout: DEFAULT_PRINT_LAYOUT,
      })
      expect(imposedReply).toMatchObject({ t: 'reply', ok: true })
      const imposed = imposedReply.value as { ok: boolean; path: string }
      expect(imposed.ok).toBe(true)
      const chunkReply = await invoke('pdf:read-file-chunk', [imposed.path, 0, 8])
      expect(chunkReply).toMatchObject({ t: 'reply', ok: true })
      const releasedReply = await invoke('pdf:release-print-sheets', imposed.path)
      expect(releasedReply).toMatchObject({ t: 'reply', ok: true })
      const missingReply = await invoke('pdf:read-file-chunk', [imposed.path, 0, 8])
      expect(missingReply.ok).toBe(false)
    } finally {
      ws.close()
      await handle.close()
    }
  }, 30_000)
})
