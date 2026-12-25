import { spawn } from 'node:child_process'
import { once } from 'node:events'
import { cp, mkdtemp, rm, readFile, mkdir, copyFile, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { createServer } from 'node:net'
import { strict as assert } from 'node:assert'
import { PDFDocument } from 'pdf-lib'
import WebSocket from 'ws'
import { unzipSync } from 'fflate'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js'
import {
  altChunkHtml,
  checkAltChunk,
  checkHtmlExport,
  exportHtml,
  exportImage,
} from './check-shared-docx.mjs'

const root = await mkdtemp(join(tmpdir(), 'genoffice-node-pdf-'))
const extraRoot = await mkdtemp(join(tmpdir(), 'genoffice-watch-'))
await writeFile(join(root, 'app-settings.json'), JSON.stringify({ defaultSaveDir: root }))
async function freePort() {
  const listener = createServer().listen(0, '127.0.0.1')
  await once(listener, 'listening')
  const { port } = listener.address()
  await new Promise((resolve) => listener.close(resolve))
  return port
}
const port = await freePort()
const deployment = process.argv.includes('--package')
  ? await mkdtemp(join(tmpdir(), 'genoffice-web-'))
  : null
if (deployment) await cp('dist/web', deployment, { recursive: true })
const entry = resolve(deployment ?? '.', 'apps/shell/out/web-server.cjs')
const env = {
  ...process.env,
  GENOFFICE_WEB_USER_DATA: root,
  GENOFFICE_WEB_HOST: '127.0.0.1',
  GENOFFICE_WEB_TOKEN: '',
}
if (deployment) {
  for (const key of [
    'NODE_PATH',
    'GENOFFICE_ROOT',
    'GENOFFICE_PDFIUM_WASM',
    'GENOFFICE_EXTRACT_WORKER',
    'XLSX_SIDECAR_PATH',
  ])
    delete env[key]
}
const server = spawn(process.execPath, [entry, '--port', String(port)], {
  cwd: root,
  env,
  windowsHide: true,
  stdio: ['ignore', 'pipe', 'pipe'],
})
const failures = []
server.once('exit', (code, signal) => {
  if (!server.killed) console.error('Standalone server exited unexpectedly:', code, signal)
})
server.stderr.on('data', (chunk) => {
  process.stderr.write(chunk)
  if (/send handler failed|No handler for|request failed/.test(chunk.toString()))
    failures.push(chunk.toString())
})
const sockets = []
const timeout = setTimeout(() => {
  console.error('Standalone verification deadline exceeded')
  server.kill()
  for (const ws of sockets) ws.terminate()
}, 300000)
async function checkMcp(home) {
  assert.equal((await home('home:get-mcp-status')).running, false)
  const mcpPort = await freePort()
  const client = new Client({ name: 'genoffice-web-check', version: '1.0' })
  try {
    const status = await home('home:set-mcp-settings', {
      enabled: true,
      logging: true,
      background: true,
      port: mcpPort,
    })
    assert.equal(status.running, true, JSON.stringify(status))
    assert.deepEqual(await home('home:get-mcp-status'), status)
    console.log('Standalone MCP: connecting to the configured service')
    await client.connect(new StreamableHTTPClientTransport(new URL(status.url + '/mcp')))
    console.log('Standalone MCP: listing tools')
    const tools = (await client.listTools()).tools.map((tool) => tool.name)
    for (const name of ['read_docx', 'read_pdf', 'create_docx', 'create_pptx', 'create_xlsx'])
      assert(tools.includes(name), name)
    assert(!tools.includes('create_session') && !tools.includes('open_in_genoffice'))
    console.log('Standalone MCP: creating a document')
    const create = await client.callTool({
      name: 'create_docx',
      arguments: { title: 'MCP', content: 'Shared backend' },
    })
    assert(!create.isError, JSON.stringify(create.content))
    const file = JSON.parse(create.content[0].text).path
    assert.equal(dirname(file), root)
    console.log('Standalone MCP: reading the saved document')
    const read = await client.callTool({ name: 'read_docx', arguments: { path: file } })
    assert.match(JSON.parse(read.content[0].text).text, /Shared backend/)
    console.log('Standalone MCP: converting the saved document through the browser editor')
    const result = await client.callTool({
      name: 'convert_document',
      arguments: { path: file, to: 'pdf' },
    })
    assert(!result.isError, JSON.stringify(result.content))
    const converted = JSON.parse(result.content[0].text)
    assert.equal(converted.via, 'web-renderer')
    assert.equal(dirname(converted.path), root)
    const { checkPdf } = await import('./check-web-conversion.mjs')
    await checkPdf(await readFile(converted.path), /Shared backend/)
    assert((await home('home:get-mcp-logs')).length > 0)
  } finally {
    await client.close()
  }
  assert.equal((await home('home:set-mcp-settings', { enabled: false })).running, false)
  console.log(
    'Standalone MCP: settings, tool discovery, CLI DOCX write/read, PDF export, logs and shutdown passed',
  )
}

async function run() {
  let output = ''
  for await (const chunk of server.stdout.iterator({ destroyOnReturn: false })) {
    output += chunk.toString()
    if (output.includes('token auth is always on')) break
  }
  server.stdout.resume()
  const token = output.match(/\?token=([a-f0-9]+)/)?.[1]
  assert(token, 'Standalone server did not start')
  const mcpOnly = process.argv.includes('--mcp-only')
  const conversionOnly = process.argv.includes('--conversion-only')
  if (conversionOnly || (deployment && !mcpOnly)) {
    const { checkWebConversion, checkHomeExport } = await import('./check-web-conversion.mjs')
    await checkWebConversion('http://127.0.0.1:' + port, token)
    const recent = await readFile(join(root, 'recent.json'), 'utf8').catch((error) => {
      if (error.code === 'ENOENT') return '[]'
      throw error
    })
    assert.deepEqual(JSON.parse(recent), [], 'Background exports should not appear in Recent')
    await checkHomeExport('http://127.0.0.1:' + port, token)
    if (conversionOnly) return
  }
  if (!mcpOnly && (deployment || process.argv.includes('--browser'))) {
    const { checkWebPages } = await import('./smoke-web-pages.mjs')
    await checkWebPages('http://127.0.0.1:' + port, token, undefined, true)
  }
  const opened = []
  let outputPath, suggestedPath
  let pickedFiles = []
  const routes = []
  const changed = new Set()
  async function connect(route = '/pdf/?new=1') {
    const ws = new WebSocket('ws://127.0.0.1:' + port + route + '&token=' + token, {
      origin: 'http://127.0.0.1:' + port,
    })
    sockets.push(ws)
    await once(ws, 'open')
    let seq = 0
    const pending = new Map()
    ws.on('close', (code, reason) => {
      for (const waiter of pending.values())
        waiter.reject(new Error('Connection closed (' + code + '): ' + reason.toString()))
    })
    ws.on('message', (data) => {
      const frame = JSON.parse(data.toString())
      if (
        frame.t === 'event' &&
        frame.channel === 'home:folder-changed' &&
        frame.args[0].includes(extraRoot)
      )
        changed.add(ws)
      if (frame.t === 'event' && frame.channel === 'web:dialog') {
        const [request] = frame.args
        if (request.options.kind === 'open') {
          ws.send(
            JSON.stringify({
              t: 'dialog-response',
              id: request.id,
              result: { canceled: false, filePaths: pickedFiles },
            }),
          )
          return
        }
        if (request.options.kind === 'message') {
          assert.match(request.options.detail, /External\.md/)
          const response = request.options.buttons.indexOf('Restore')
          assert(response > 0)
          ws.send(
            JSON.stringify({
              t: 'dialog-response',
              id: request.id,
              result: { canceled: false, response },
            }),
          )
          return
        }
        assert.equal(request.options.kind, 'save')
        suggestedPath = request.options.defaultPath
        ws.send(
          JSON.stringify({
            t: 'dialog-response',
            id: request.id,
            result: { canceled: false, filePath: outputPath },
          }),
        )
      }
      if (frame.t === 'open-url') {
        routes.push(frame.url)
        opened.push(decodeURIComponent(frame.url))
      }
      if (frame.t === 'reply') {
        const waiter = pending.get(frame.id)
        pending.delete(frame.id)
        if (frame.ok) waiter.resolve(frame.value)
        else waiter.reject(new Error(frame.error))
      }
    })
    return (channel, ...args) =>
      new Promise((resolve, reject) => {
        if (ws.readyState !== WebSocket.OPEN)
          return reject(new Error('Bridge closed before ' + channel))
        const id = ++seq
        pending.set(id, { resolve, reject })
        ws.send(JSON.stringify({ t: 'invoke', channel, id, args }))
      })
  }
  if (mcpOnly) {
    const home = await connect('/home/?test=1')
    await checkMcp(home)
    return
  }
  const call = await connect()
  const other = await connect()
  const path = await call('pdf:consume-pending')
  const otherPath = await other('pdf:consume-pending')
  assert(path && otherPath && path !== otherPath)
  const original = await readFile(path)
  const { ok, snapshot } = await call('pdf:snapshot-file', path)
  assert(ok && snapshot)
  assert.equal((await call('pdf:insert-blank-page', { path, afterPageIndex: 0 })).ok, true)
  assert.equal((await PDFDocument.load(await readFile(path))).getPageCount(), 2)
  assert.equal((await other('pdf:restore-file', { path: otherPath, snapshot })).ok, false)
  assert.equal((await call('pdf:restore-file', { path, snapshot })).ok, true)
  assert.deepEqual(await readFile(path), original)
  await call('pdf:drop-snapshots', [snapshot])
  assert.equal((await call('pdf:restore-file', { path, snapshot })).ok, false)
  assert.deepEqual(await call('pdf:list-system-certificates'), {
    certs: [],
    issues: ['platform-unsupported'],
  })
  console.log(
    'Standalone WebSocket PDF: new, insert, undo, isolation, release and store boundary passed',
  )
  const doc = await PDFDocument.create()
  const page = doc.addPage([600, 800])
  page.drawText('GenOffice export verification', { x: 48, y: 700, size: 18 })
  await writeFile(path, await doc.save())
  const parts = { docx: 'word/document.xml', xlsx: 'xl/workbook.xml', pptx: 'ppt/presentation.xml' }
  for (const format of ['docx', 'xlsx', 'pptx', 'md', 'html']) {
    outputPath = join(root, 'converted.' + format)
    const result = await call('pdf:convert-office', format)
    assert.equal(result.ok, true, JSON.stringify(result))
    assert.equal(result.path, outputPath)
    assert.equal(result.pages, 1)
    const data = await readFile(outputPath)
    if (format in parts) {
      const zip = unzipSync(data)
      assert(zip[parts[format]]?.length, format + ' missing Office document')
    } else {
      assert.match(data.toString('utf8'), /GenOffice export verification/)
      if (format === 'html') assert.match(data.toString('utf8'), /<!doctype html>/i)
    }
    assert(
      opened.some((url) => url.endsWith('converted.' + format)),
      format + ' was not opened',
    )
    console.log('Standalone PDF -> ' + format + ': ' + data.length + ' bytes')
  }
  const [a, b] = await Promise.all([connect('/sheets/?new=1'), connect('/sheets/?new=1')])
  assert.equal(await a('sheets:has-queued-workbook'), true)
  const [first, second] = await Promise.all([a('workbook:select'), b('workbook:select')])
  assert(first.unsavedNew && second.unsavedNew && first.needsSaveAs && second.needsSaveAs)
  assert.notEqual(first.name, second.name)
  await assert.rejects(
    b('workbook:read-range', {
      sessionId: first.sessionId,
      sheetId: first.sheets[0].id,
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
    }),
    /Unknown workbook session/,
  )
  outputPath = join(root, 'saved.xlsx')
  const saved = await a('workbook:save', {
    sessionId: first.sessionId,
    mode: 'save',
    edits: [
      {
        sheetId: first.sheets[0].id,
        row: 0,
        column: 0,
        writeValue: true,
        value: 'Shared Workbook',
      },
    ],
    structuralOps: [],
    sheetOps: [],
    sheetOrder: [],
  })
  assert.equal(saved.file.path, outputPath)
  await a('workbook:close', saved.file.sessionId)
  await b('workbook:close', second.sessionId)
  for (const source of [first.path, second.path])
    await assert.rejects(readFile(source), { code: 'ENOENT' })
  const c = await connect('/sheets/?path=' + encodeURIComponent(outputPath))
  const reopened = await c('workbook:select')
  const grid = await c('workbook:read-range', {
    sessionId: reopened.sessionId,
    sheetId: reopened.sheets[0].id,
    range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
  })
  assert.match(JSON.stringify(grid.cells), /Shared Workbook/)
  await c('workbook:close', reopened.sessionId)
  console.log(
    'Standalone Sheets: two new tabs, isolation, edit, Save As, cleanup and reopen passed',
  )
  const home = await connect('/home/?test=1')
  const outsideFile = join(extraRoot, 'Chosen #1.md')
  await writeFile(outsideFile, '# Picked')
  const routeCount = routes.length
  assert.equal(await home('home:open-path', outsideFile), 'refused')
  assert.equal(await home('home:open-path', join(root, 'missing.pdf')), 'missing')
  const unsupported = join(root, 'unsupported.rtf')
  await writeFile(unsupported, 'unsupported')
  assert.equal(await home('home:open-path', unsupported), 'refused')
  assert.equal(routes.length, routeCount)
  await home('home:open-path', path, { page: 2 })
  assert.equal(routes.at(-1), '/pdf/?path=' + encodeURIComponent(path) + '&page=2')
  pickedFiles = [outsideFile, unsupported, path]
  await home('home:browse')
  assert.deepEqual(routes.slice(routeCount + 1), [
    '/markdown/?path=' + encodeURIComponent(outsideFile),
    '/pdf/?path=' + encodeURIComponent(path),
  ])
  assert.equal(await home('home:open-path', outsideFile), 'refused')
  console.log('Standalone Home: scoped opens, PDF deep links and multi-file browsing passed')
  await checkMcp(home)
  const start = routes.length
  await home('home:open-cloud-project', 'https://other.invalid/')
  assert.equal(routes.length, start)
  await home('home:open-cloud-project', '/projects/123')
  await home('home:open-github-repo')
  await home('home:open-credit-usage')
  await home('home:open-genteam')
  assert.deepEqual(routes.slice(start), [
    'https://www.genspark.ai/projects/123',
    'https://github.com/genspark-ai/genoffice',
    'https://www.genspark.ai/credit-usage',
    'https://genoffice.ai/join',
  ])
  const view = (app, file) => connect('/' + app + '/?path=' + encodeURIComponent(file))
  const before = join(root, 'before')
  const after = join(root, 'after')
  await mkdir(before)
  for (const ext of ['docx', 'xlsx', 'pdf'])
    await copyFile(
      ext === 'pdf' ? path : join(root, 'converted.' + ext),
      join(before, 'document.' + ext),
    )
  const docs = await view('docs', join(before, 'document.docx'))
  const bytes = {
    __genofficeBytes: (await readFile(join(before, 'document.docx'))).toString('base64'),
  }
  assert.equal((await docs('docs:consume-pending-open')).path, join(before, 'document.docx'))
  await docs('docs:open-result-tab', bytes)
  const resultRoute = routes.at(-1)
  assert.match(resultRoute, /^\/docs\/\?result=/)
  const resultTab = await connect(resultRoute)
  const unsavedResult = await resultTab('docs:consume-pending-open')
  assert(unsavedResult.unsaved && unsavedResult.template && !unsavedResult.path)
  const response = await fetch('http://127.0.0.1:' + port + unsavedResult.dataUrl, {
    headers: { Authorization: 'Bearer ' + token },
  })
  assert.equal(response.status, 200)
  assert.equal(Buffer.from(await response.arrayBuffer()).toString('base64'), bytes.__genofficeBytes)
  assert.equal(await (await connect(resultRoute))('docs:consume-pending-open'), null)
  console.log('Standalone Docs: one-shot, unsaved result tab passed')
  const chunk = await docs('docs:altchunk-html-to-docx', altChunkHtml)
  checkAltChunk(Buffer.from(chunk.__genofficeBytes, 'base64'))
  const pdf = await view('pdf', join(before, 'document.pdf'))
  assert.equal(await pdf('pdf:consume-pending'), join(before, 'document.pdf'))
  const sheets = await view('sheets', join(before, 'document.xlsx'))
  const workbook = await sheets('workbook:select')
  const chat = await sheets('project:resolveChat', { sessionId: workbook.sessionId })
  assert.deepEqual(
    chat,
    await sheets('project:resolveChat', { filePath: join(before, 'document.xlsx') }),
  )
  assert.notDeepEqual(chat, await b('project:resolveChat', { sessionId: workbook.sessionId }))
  await sheets('project:appendChat', { ...chat, role: 'user', text: 'Remember this workbook' })
  const slides = await connect('/slides/?new=1')
  await slides('slides:new-blank', 1280)
  const op = { op: 'duplicateSlide', target: { slide: 0 } }
  const result = await slides('slides:apply-txn', { ops: [op] })
  assert.equal(result.applied, true)
  assert.equal(result.slides.length, 2)
  assert.equal((await slides('slides:undo')).length, 1)
  assert.equal((await slides('slides:redo')).length, 2)
  const previewSources = [
    join(before, 'document.docx'),
    join(root, 'saved.xlsx'),
    join(root, 'converted.pptx'),
  ]
  for (const source of previewSources) {
    pickedFiles = [source]
    const picked = await slides('slides:pick-object-file')
    assert(picked?.token, 'Could not pick ' + source)
    console.log('Standalone Slides: rendering ' + picked.name)
    const object = await slides('slides:insert-object', {
      slideIndex: 0,
      token: picked.token,
      displayAsIcon: false,
      iconBase64: '',
      wPx: 96,
      hPx: 48,
      fitWidthPx: 1280,
    })
    assert.equal(object?.asContent, true, 'No content preview for ' + picked.name)
  }
  pickedFiles = []
  outputPath = join(before, 'document.pptx')
  assert.equal((await slides('slides:save-as', 'document.pptx')).path, outputPath)
  const embedded = unzipSync(await readFile(outputPath))
  const graphics = Object.entries(embedded).filter(([name]) => /^ppt\/media\/.*\.png$/.test(name))
  assert.equal(graphics.length, previewSources.length, 'Saved deck must retain each object preview')
  for (const [, png] of graphics) {
    assert.equal(Buffer.from(png.subarray(0, 8)).toString('hex'), '89504e470d0a1a0a')
    assert(png.length > 100)
  }
  console.log('Standalone Slides: DOCX, XLSX and PPTX content previews saved in the deck')
  const attachment = join(before, 'notes.txt')
  await writeFile(attachment, 'Notes for this deck')
  const unrelatedSlides = await connect('/slides/?new=1')
  assert.equal((await unrelatedSlides('slides:files-read', attachment, 0, 100)).ok, false)
  assert.equal((await slides('slides:files-read', attachment, 0, 100)).text, 'Notes for this deck')
  const texts = []
  for (const [app, ext] of [
    ['markdown', 'md'],
    ['html', 'html'],
  ]) {
    const name = 'document.' + ext
    await writeFile(join(before, name), 'initial')
    const tab = await view(app, join(before, name))
    assert.equal(await tab(app + ':read-file', join(before, name)), 'initial')
    texts.push({ app, name, tab })
  }
  await writeFile(join(before, 'shared-image.svg'), exportImage)
  outputPath = join(root, 'html-export.docx')
  const html = texts.find((entry) => entry.app === 'html').tab
  const exported = await html('html:export-docx', { html: exportHtml })
  assert.equal(exported.path, outputPath, JSON.stringify(exported))
  checkHtmlExport(await readFile(outputPath))
  await writeFile(join(before, 'print.css'), '.screenOnly{display:none !important}')
  outputPath = join(root, 'relative-assets.pdf')
  const htmlPdf = await html('html:export-pdf', {
    html:
      '<!doctype html><html><head><link rel="stylesheet" href="print.css"></head>' +
      '<body>SharedPrint620<p class="screenOnly">ScreenOnly380</p></body></html>',
  })
  assert.equal(htmlPdf.path, outputPath, JSON.stringify(htmlPdf))
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const printed = getDocument({ data: Uint8Array.from(await readFile(outputPath)), verbosity: 0 })
  try {
    const page = await (await printed.promise).getPage(1)
    const text = (await page.getTextContent()).items.map((item) => item.str ?? '').join('')
    assert.match(text, /SharedPrint620/)
    assert.doesNotMatch(text, /ScreenOnly380/)
  } finally {
    await printed.destroy()
  }
  console.log('Standalone HTML PDF: relative stylesheet and text passed')
  console.log('Standalone WebSocket: Docs altChunk table and HTML image export passed')
  const initialBoard = await (await connect('/whiteboard/?new=1'))('whiteboard:load')
  await writeFile(join(before, 'document.whiteboard'), JSON.stringify(initialBoard.board))
  const board = await view('whiteboard', join(before, 'document.whiteboard'))
  assert.equal((await board('whiteboard:load')).path, join(before, 'document.whiteboard'))
  const moved = await home('home:folder-rename', before, 'after')
  assert.equal(moved.path, after, JSON.stringify(moved))
  assert.deepEqual(await sheets('project:resolveChat', { sessionId: workbook.sessionId }), chat)
  assert.deepEqual(
    await sheets('project:resolveChat', { filePath: join(after, 'document.xlsx') }),
    chat,
  )
  assert.equal((await sheets('project:loadChat', chat))[0]?.text, 'Remember this workbook')
  for (const { app, name, tab } of texts) {
    const text = 'updated ' + app
    const saved = await tab(app + ':save', { mode: 'save', text })
    assert.equal(saved.path, join(after, name), JSON.stringify(saved))
    assert.equal(await readFile(saved.path, 'utf8'), text)
  }
  assert.equal((await docs('docs:save', join(before, 'document.docx'), bytes, true)).ok, false)
  assert.equal((await docs('docs:save', join(after, 'document.docx'), bytes, true)).ok, true)
  const newPdf = join(after, 'document.pdf')
  assert.equal(await pdf('pdf:consume-pending'), newPdf)
  assert.equal((await pdf('pdf:insert-blank-page', { path: newPdf, afterPageIndex: 0 })).ok, true)
  assert.equal((await PDFDocument.load(await readFile(newPdf))).getPageCount(), 2)
  assert.equal((await slides('slides:save')).path, join(after, 'document.pptx'))
  assert.deepEqual(await slides('slides:recent'), [join(after, 'document.pptx')])
  assert.equal((await slides('slides:files-read', attachment, 0, 100)).ok, false)
  assert.equal(
    (await slides('slides:files-read', join(after, 'notes.txt'), 0, 100)).text,
    'Notes for this deck',
  )
  console.log(
    'Standalone Slides: deck-relative attachment access, tab isolation and folder rename passed',
  )
  assert.equal((await board('whiteboard:load')).path, join(after, 'document.whiteboard'))
  await board('whiteboard:update', initialBoard.board, 1)
  assert.equal(await board('whiteboard:auto-save'), true)
  const updated = await sheets('workbook:save', {
    sessionId: workbook.sessionId,
    mode: 'save',
    edits: [
      { sheetId: workbook.sheets[0].id, row: 0, column: 0, writeValue: true, value: 'After move' },
    ],
    structuralOps: [],
    sheetOps: [],
    sheetOrder: [],
  })
  assert.equal(updated.file.path, join(after, 'document.xlsx'))
  await sheets('workbook:close', updated.file.sessionId)
  await assert.rejects(stat(before), { code: 'ENOENT' })
  console.log(
    'Standalone: renamed directory followed by all seven open editors; old directory absent',
  )

  const folder = join(root, 'Team #1 & 示例')
  await mkdir(folder)
  async function newTab(kind, dir = folder) {
    const count = routes.length
    await home('home:new-' + kind, { dir })
    assert.equal(routes.length, count + 1)
    const url = routes.at(-1)
    assert.equal(new URL(url, 'http://localhost').searchParams.get('dir'), dir)
    return connect(url)
  }
  const tab = await newTab('doc')
  const newDoc = await tab('docs:save-new', 'Report.docx', bytes)
  assert.equal(newDoc.path, join(folder, 'Report.docx'), JSON.stringify(newDoc))
  const deck = await newTab('slide')
  await deck('slides:new-blank', 1280)
  assert.equal(dirname((await deck('slides:save')).path), folder)
  assert.equal(dirname(await (await newTab('pdf'))('pdf:consume-pending')), folder)
  for (const kind of ['markdown', 'html']) {
    const editor = await newTab(kind)
    const saved = await editor(kind + ':save', {
      mode: 'save',
      text: 'New content',
      suggestedName: 'Draft',
    })
    assert.equal(dirname(saved.path), folder)
    assert.equal(await readFile(saved.path, 'utf8'), 'New content')
  }
  const sheet = await newTab('sheet')
  const book = await sheet('workbook:select')
  outputPath = join(root, 'Chosen.xlsx')
  const sheetSave = await sheet('workbook:save', {
    sessionId: book.sessionId,
    mode: 'save',
    edits: [],
    structuralOps: [],
    sheetOps: [],
    sheetOrder: [],
  })
  assert.equal(dirname(suggestedPath), folder)
  assert.equal(sheetSave.file.path, outputPath)
  await sheet('workbook:close', sheetSave.file.sessionId)
  const drawing = await newTab('whiteboard')
  await drawing('whiteboard:load')
  outputPath = join(root, 'Chosen.whiteboard')
  assert.equal(await drawing('whiteboard:save', false), true)
  assert.equal(dirname(suggestedPath), folder)
  assert.equal((await drawing('whiteboard:load')).path, outputPath)
  const outside = await newTab('html', dirname(root))
  const fallback = await outside('html:save', {
    mode: 'save',
    text: 'Fallback',
    suggestedName: 'Inside',
  })
  assert.equal(dirname(fallback.path), root)
  console.log(
    'Standalone Home: all seven first-save folders, explicit destinations and root fallback passed',
  )
  const beforeDrop = routes.length
  const droppedFile = join(after, 'document.docx')
  const added = await home('home:folder-root-drop', [extraRoot, droppedFile])
  assert.deepEqual(
    added.map((entry) => entry.path),
    [extraRoot],
  )
  assert.equal(routes.length, beforeDrop + 1)
  assert.equal(new URL(routes.at(-1), 'http://localhost').searchParams.get('path'), droppedFile)
  await writeFile(join(extraRoot, 'External.md'), 'Edited outside GenOffice')
  const deadline = Date.now() + 5000
  while (changed.size < 2 && Date.now() < deadline)
    await new Promise((resolve) => setTimeout(resolve, 50))
  assert(changed.size >= 2, 'Expected directory updates in multiple tabs')
  const externalFile = join(extraRoot, 'External.md')
  await home('home:delete-files', [externalFile])
  await assert.rejects(stat(externalFile), { code: 'ENOENT' })
  await home('home:open-trash')
  assert.equal(await readFile(externalFile, 'utf8'), 'Edited outside GenOffice')
  console.log('Standalone Home: extra-root file trash and restore passed')
  await home('home:folder-root-remove', extraRoot)
  assert(!(await home('home:folder-roots')).some((entry) => entry.path === extraRoot))
  console.log('Standalone Home: file drop opens once; external directory change broadcast passed')
}

try {
  await run()
  assert.deepEqual(failures, [])
} finally {
  clearTimeout(timeout)
  for (const ws of sockets) ws.terminate()
  if (server.exitCode === null && server.signalCode === null) {
    const stopped = once(server, 'exit')
    server.kill()
    await stopped
  }
  if (deployment) await rm(deployment, { recursive: true, force: true, maxRetries: 4 })
  await rm(extraRoot, { recursive: true, force: true, maxRetries: 4 })
  await rm(root, { recursive: true, force: true, maxRetries: 4 })
}
