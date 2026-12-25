import { strict as assert } from 'node:assert'
import { randomUUID } from 'node:crypto'
import { WebSocket } from 'ws'
import { fork } from 'node:child_process'
import { once } from 'node:events'
import { copyFile, mkdtemp, rm, readFile, writeFile } from 'node:fs/promises'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { checkDesktopPrint } from './check-shared-print.mjs'
import { checkWebPages } from './smoke-web-pages.mjs'
import {
  altChunkHtml,
  checkAltChunk,
  checkHtmlExport,
  exportHtml,
  exportImage,
} from './check-shared-docx.mjs'

async function checkDesktopPreviews(desktop, home, findEditor, root, dir, docx) {
  const blanks = join(root, 'apps/shell/build/shell-new')
  const deck = join(dir, 'objects.pptx')
  const workbook = join(dir, 'values.xlsx')
  const files = unzipSync(await readFile(join(blanks, 'blank.xlsx')))
  const sheet = 'xl/worksheets/sheet1.xml'
  files[sheet] = strToU8(strFromU8(files[sheet]).replace('<sheetData>',
    '<sheetData><row r="1"><c r="A1"><v>123456</v></c></row>'))
  await writeFile(workbook, zipSync(files))
  await copyFile(join(blanks, 'blank.pptx'), deck)
  await home.evaluate((path) => window.aiOffice.openPath(path), deck)
  const slides = await findEditor('slides')
  await slides.waitForFunction(async () => Boolean(await window.slidesApi?.getLayouts()))
  const sources = [docx, workbook, join(root, 'packages/pptx-engine/tests/fixtures/01_standard_business.pptx')]
  for (const source of sources) {
    console.log('[desktop] Checking embedded ' + source.split('.').pop())
    await desktop.evaluate(({ dialog, ipcMain }, file) => {
      const channel = ({ docx: 'docs', xlsx: 'sheets', pptx: 'slides' })[file.split('.').pop()]
      globalThis.previewReport = null
      ipcMain.once(channel + ':headless-export-done', (_event, result) => { globalThis.previewReport = result })
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [file] })
      dialog.showSaveDialog = async () => ({ canceled: true })
    }, source)
    const result = await slides.evaluate(async () => {
      const picked = await window.slidesApi.pickObjectFile()
      return window.slidesApi.insertObject({
        slideIndex: 0, token: picked.token, displayAsIcon: false, iconBase64: '',
        wPx: 96, hPx: 48, fitWidthPx: 1280,
      })
    })
    const report = await desktop.evaluate(() => globalThis.previewReport)
    assert.equal(report?.ok, true, 'Desktop PDF failed: ' + JSON.stringify(report))
    assert.equal(result?.asContent, true, 'Desktop preview failed: ' + source)
  }
  const saved = await slides.evaluate(() => window.slidesApi.save())
  assert.equal(saved?.ok, true, JSON.stringify(saved))
  const archive = unzipSync(await readFile(deck))
  const images = Object.entries(archive).filter(([path]) => /^ppt\/media\/.*\.png$/.test(path))
  assert.equal(images.length, sources.length)
  for (const [, image] of images) assert(image.length > 100)
  console.log('Electron Slides: DOCX, XLSX and PPTX content previews saved in the deck')
}

export async function auditRunningHosts(root, contract, oneWay, { webOnly = false } = {}) {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-rpc-check-'))
  const shell = join(root, 'apps', 'shell')
  const token = randomUUID()
  const documentPath = join(dir, 'shared.md')
  const htmlPath = join(dir, 'shared.html')
  const docxPath = join(dir, 'shared.docx')
  await Promise.all([
    writeFile(documentPath, '# Shared\n'),
    writeFile(htmlPath, exportHtml),
    writeFile(join(dir, 'shared-image.svg'), exportImage),
  ])
  const node = fork(join(shell, 'out', 'web-server.cjs'), ['--host', '127.0.0.1', '--port', '0'], {
    env: { ...process.env, GENOFFICE_WEB_USER_DATA: dir, GENOFFICE_WEB_TOKEN: token },
    windowsHide: true,
    stdio: ['ignore', 'ignore', 'inherit', 'ipc'],
  })
  let desktop
  try {
    const ready = await new Promise((resolve, reject) => {
      const timeout = setTimeout(() => reject(new Error('Standalone startup timeout')), 30000)
      node.once('message', (message) => {
        clearTimeout(timeout)
        resolve(message)
      })
      node.once('exit', (code) => {
        clearTimeout(timeout)
        reject(new Error('Standalone exited: ' + code))
      })
      node.once('error', reject)
    })
    assert.equal(ready.type, 'genoffice:ready')
    const health = await (await fetch(ready.url + '/health')).json()
    assert.equal(health.methods, ready.methods.length)
    const missing = [...contract].filter((name) => !ready.methods.includes(name))
    const extra = ready.methods.filter((name) => !contract.has(name))
    console.log('Standalone ' + health.methods + '; missing:', missing, 'extra:', extra)
    assert.deepEqual(missing, [])
    assert.deepEqual(extra, [])
    if (webOnly) return
    const { _electron: electron } = await import('playwright')
    const { ELECTRON_RUN_AS_NODE: ignored, ...env } = process.env
    await writeFile(
      join(dir, 'app-settings.json'),
      JSON.stringify({ onboardingSeen: true, analyticsEnabled: false, autoUpdateCheck: false }),
    )
    desktop = await electron.launch({
      executablePath: createRequire(join(shell, 'package.json'))('electron'),
      args: [shell, documentPath, '--web-server', '--web-host', '127.0.0.1', '--web-port', '0'],
      env: {
        ...env,
        GENOFFICE_USER_DATA: dir,
        GENOFFICE_NO_SPARE_VIEW: '1',
        GENOFFICE_E2E: '1',
        GENOFFICE_LANG: 'en',
      },
      timeout: 30000,
    })
    const unbound = await desktop.evaluate(
      ({ ipcMain }, checks) => {
        // Electron exposes listenerCount for send and stores handle listeners separately.
        return checks.filter(([name, send]) =>
          send ? !ipcMain.listenerCount(name) : !ipcMain._invokeHandlers.has(name),
        )
      },
      [...contract].map((name) => [name, oneWay.has(name)]),
    )
    console.log('Electron missing IPC bindings:', unbound)
    assert.deepEqual(unbound, [])
    async function findPage(matches, description) {
      const deadline = Date.now() + 30000
      let page = desktop.windows().find(matches)
      while (!page && Date.now() < deadline) {
        await desktop.waitForEvent('window', { timeout: 500 }).catch(() => {})
        page = desktop.windows().find(matches)
      }
      assert(page, description + ' did not open')
      return page
    }
    const findEditor = (app) =>
      findPage((page) => page.url().includes('://' + app + '/'), app + ' tab')
    desktop.on('window', (page) =>
      page.on('pageerror', (error) => console.error('Editor error:', error.message)),
    )
    console.log('[desktop] Checking Markdown')
    const editor = await findEditor('markdown')
    await editor.locator('.doc-editor h1').waitFor()
    const result = await editor.evaluate(() =>
      window.markdownApi.save({ mode: 'save', text: '# Desktop edit' }),
    )
    assert.equal(result.path, documentPath, JSON.stringify(result))
    assert.equal(await readFile(documentPath, 'utf8'), '# Desktop edit')

    console.log('[desktop] Checking Home navigation')
    const homeUrl = pathToFileURL(join(shell, 'out', 'renderer', 'index.html')).href
    const home = await findPage((page) => page.url().split(/[?#]/)[0] === homeUrl, 'Home window')
    await home.waitForFunction(() => window.aiOffice)
    assert.equal(await home.evaluate((file) => window.aiOffice.openPath(file), htmlPath), undefined)
    const html = await findEditor('html')
    await html.waitForFunction(() => window.htmlApi)
    await desktop.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath })
    }, docxPath)
    console.log('[desktop] Checking HTML conversion')
    await html.waitForFunction(() => document.querySelector('#root')?.childElementCount > 0)
    const exported = await html.evaluate(
      (markup) => window.htmlApi.exportDocx({ html: markup }),
      exportHtml,
    )
    assert.equal(exported.path, docxPath, JSON.stringify(exported))
    checkHtmlExport(await readFile(docxPath))
    console.log('[desktop] Checking DOCX conversion')
    const docs = await findEditor('docs')
    await docs.waitForFunction(() => window.desktop?.convertAltChunkHtml)
    const chunk = await docs.evaluate(async (markup) => {
      const bytes = await window.desktop.convertAltChunkHtml(markup)
      return Array.from(bytes ?? [])
    }, altChunkHtml)
    checkAltChunk(chunk)
    console.log('Electron preload: HTML image export and Docs altChunk table passed')

    await checkDesktopPrint(docs)
    await checkDesktopPreviews(desktop, home, findEditor, root, dir, docxPath)
    const share = await docs.evaluate(() => window.webShareApi.status())
    assert(share.running && share.localUrl, share.error ?? 'Embedded Web server unavailable')
    const local = new URL(share.localUrl)
    await checkWebPages(local.origin, local.searchParams.get('token'))
    await desktop.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false })
    })
    await desktop.close()
    desktop = undefined
    const url = new URL('/markdown/', ready.url)
    url.protocol = 'ws:'
    url.searchParams.set('token', token)
    url.searchParams.set('path', documentPath)
    const socket = new WebSocket(url, { origin: ready.url })
    try {
      await once(socket, 'open', { signal: AbortSignal.timeout(10000) })
      let id = 0
      const invoke = (channel, ...args) =>
        new Promise((resolve, reject) => {
          const timer = setTimeout(() => reject(new Error('Timeout: ' + channel)), 10000)
          const request = ++id
          function reply(data) {
            const frame = JSON.parse(data.toString())
            if (frame.t !== 'reply' || frame.id !== request) return
            socket.off('message', reply)
            clearTimeout(timer)
            if (frame.ok) resolve(frame.value)
            else reject(new Error(frame.error))
          }
          socket.on('message', reply)
          socket.send(JSON.stringify({ t: 'invoke', channel, id: request, args }))
        })
      assert.equal(await invoke('markdown:read-file', documentPath), '# Desktop edit')
      const saved = await invoke('markdown:save', { mode: 'save', text: '# Node edit' })
      assert.equal(saved.path, documentPath, JSON.stringify(saved))
      assert.equal(await readFile(documentPath, 'utf8'), '# Node edit')
      console.log('Electron preload -> standalone Node WebSocket: Markdown save/reopen/edit passed')
    } finally {
      socket.terminate()
    }
  } catch (error) {
    console.error(error)
    throw error
  } finally {
    if (node.exitCode === null && node.signalCode === null) {
      const exited = once(node, 'exit')
      node.kill()
      await exited
    }
    if (desktop) {
      // Only this isolated test instance can be left waiting on a close prompt.
      const app = desktop
      const timeout = setTimeout(() => app.process().kill(), 5000)
      try {
        await app.evaluate(({ dialog }) => {
          dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false })
        }).catch(() => {})
        await app.close()
      } finally {
        clearTimeout(timeout)
      }
    }
    await rm(dir, { recursive: true, force: true, maxRetries: 5 })
  }
}
