import { strict as assert } from 'node:assert'
import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { checkBrowserPrint } from './check-shared-print.mjs'
import { checkBrowserFiles } from './check-browser-files.mjs'

async function checkBrowserPrinter(page, app) {
  const result = await page.evaluate(async (app) => {
    const sheets = []
    const capture = (view) =>
      sheets.push({
        text: view.document.body.textContent.slice(0, 256),
        widths: Array.from(view.document.images, (img) => img.naturalWidth),
      })
    const observe = (event) => {
      const frame = event.target
      if (frame instanceof HTMLIFrameElement && frame.hasAttribute('srcdoc')) {
        frame.contentWindow.print = () => capture(frame.contentWindow)
      }
    }
    document.addEventListener('load', observe, true)
    const original = window.print
    window.print = () => capture(window)
    try {
      let outcome
      if (app === 'sheets') {
        outcome = await window.desktopApi.printWorkbook({
          fileName: 'sample.xlsx',
          html: '<html><body><table><tr><td>Printed A1</td></tr></table></body></html>',
          pageSize: 'A4',
          landscape: false,
          scale: 1,
          margins: { left: 0, right: 0, top: 0, bottom: 0 },
        })
      } else if (app === 'slides') {
        const png = document.createElement('canvas').toDataURL().split(',')[1]
        outcome = await window.slidesApi.printSlides({
          pngsBase64: [png, png],
          widthPx: 300,
          heightPx: 150,
          layout: 'handout2',
        })
      } else if (app === 'docs') outcome = await window.desktop.print(1, { deviceName: null })
      else outcome = await window.pdfApi.print({})
      return { outcome, sheets }
    } finally {
      document.removeEventListener('load', observe, true)
      window.print = original
    }
  }, app)
  assert(result.outcome.ok, result.outcome.error)
  assert.equal(result.sheets.length, 1)
  if (app === 'slides') assert.deepEqual(result.sheets[0].widths, [300, 300])
  if (app === 'sheets') assert.equal(result.sheets[0].text, 'Printed A1')
  console.log('[web] ' + app + ' browser print handoff passed')
}

async function checkBoardTransfer(board, errors) {
  const insert = (kind) =>
    board.evaluate(async (kind) => {
      const canvas = document.createElement('canvas')
      const ctx = canvas.getContext('2d')
      ctx.fillStyle = '#008050'
      ctx.fillRect(3, 4, 60, 50)
      await window.whiteboard.insertPicture(kind, canvas.toDataURL(), canvas.width, canvas.height)
    }, kind)
  const [docs] = await Promise.all([board.waitForEvent('popup'), insert('docs')])
  await docs.waitForURL('**/docs/**')
  docs.on('pageerror', (e) => errors.push('board-docs: ' + e.message))
  await docs.waitForFunction(
    () => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })),
  )
  await docs.close()
  const slides = await board.context().newPage()
  slides.on('pageerror', (e) => errors.push('board-slides: ' + e.message))
  await slides.goto(new URL('/slides/?new=1', board.url()).href)
  await slides.locator('.stage-wrap canvas').first().waitFor()
  await board.bringToFront()
  const before = await slides.evaluate(() => window.slidesApi.getRenderSlides())
  await insert('slides')
  const after = await slides.evaluate(() => window.slidesApi.getRenderSlides())
  assert.notDeepEqual(before, after)
  assert.match(JSON.stringify(after), /data:image\/png;base64,/)
  await slides.waitForFunction(
    () => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })),
  )
  await slides.close()
  console.log('[web] Whiteboard image in new Docs and existing Slides tab passed')
}

async function checkBrowserClipboard(page) {
  const context = page.context()
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], {
    origin: new URL(page.url()).origin,
  })
  await page.bringToFront()
  try {
    const result = await page.evaluate(async () => {
      const api = window.slidesApi
      const canvas = document.createElement('canvas')
      const png = canvas.toDataURL().split(',')[1]
      const shape = await api.addElement({
        slideIndex: 0,
        kind: 'rect',
        xPx: 24,
        yPx: 24,
        wPx: 160,
        hPx: 80,
        fitWidthPx: 1280,
      })
      await api.copySlides({ slideIndexes: [0], pngs: [png] })
      const slide = await api.clipboardExternal()
      const clipboardToken = crypto.randomUUID()
      await api.copyElements({ slideIndex: 0, sourceIds: [shape.sourceId], clipboardToken })
      const preview = await api.copyElementsImage(clipboardToken, png)
      const elements = await api.clipboardExternal()
      const internal = await api.clipboardContents()
      await navigator.clipboard.writeText('Web paste test')
      const plain = await api.clipboardExternal()
      const formats = await api.clipboardContents()
      const image = await new Promise((resolve) => canvas.toBlob(resolve))
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': image })])
      const external = await api.clipboardExternal()
      return {
        slide: slide.kind,
        preview,
        elements: elements.kind,
        internal,
        plain,
        formats,
        image: external.kind,
        png: external.base64?.startsWith('iVBOR'),
      }
    })
    assert.equal(result.slide, 'slide')
    assert(result.preview)
    assert.equal(result.elements, 'internal')
    assert.equal(result.internal.source, 'elements')
    assert(result.internal.image)
    assert.deepEqual(result.plain, { kind: 'text', text: 'Web paste test' })
    assert.equal(result.formats.source, 'external')
    assert(result.formats.text)
    assert.equal(result.image, 'image')
    assert(result.png)
    console.log('[web] Slides editable copies and external text and image paste passed')
  } finally {
    await context.clearPermissions()
  }
}

async function checkBrowserShow(page, errors) {
  const count = await page.evaluate(async () => {
    const api = window.slidesApi
    await api.newBlank(1280)
    await api.addSlide({ sourceIndex: 0, fitWidthPx: 1280 })
    return (await api.getRenderSlides()).length
  })
  assert.equal(count, 2)
  const [popup, started] = await Promise.all([
    page.waitForEvent('popup', { timeout: 10000 }),
    page.evaluate(() => window.slidesApi.presenterStart()),
  ])
  assert(started.audience)
  popup.on('pageerror', (err) => errors.push('audience: ' + err.message))
  try {
    await page.evaluate(() => {
      window.slidesApi.onAudienceNav((action) => {
        window.showAction = action
      })
      window.slidesApi.presenterSync({
        idx: 1,
        played: 0,
        playing: false,
        fresh: true,
        ended: false,
        black: false,
      })
    })
    await popup.waitForFunction(
      () => !!window.slidesApi && document.querySelector('#root')?.childElementCount > 0,
    )
    const snapshot = await popup.evaluate(async () => {
      const api = window.slidesApi
      const state = await api.audienceReady()
      const slides = await api.getRenderSlides()
      api.audienceNav('prev')
      return { idx: state?.idx, count: slides?.length }
    })
    assert.deepEqual(snapshot, { idx: 1, count })
    await page.waitForFunction(() => window.showAction === 'prev')
    await Promise.all([
      popup.waitForEvent('close'),
      page.evaluate(() => window.slidesApi.presenterEnd()),
    ])
  } finally {
    if (!popup.isClosed()) await popup.close()
  }
  console.log('[web] Audience window, unsaved deck, initial sync, navigation and close passed')
}

const bridges = {
  home: 'aiOffice',
  docs: 'desktop',
  sheets: 'desktopApi',
  slides: 'slidesApi',
  pdf: 'pdfApi',
  markdown: 'markdownApi',
  html: 'htmlApi',
  whiteboard: 'whiteboard',
}

/** Accept the standalone access token or an already signed-in Home page. */
export async function checkWebPages(origin, auth, apps = bridges, workspace = false) {
  const signedInHome = typeof auth === 'string' ? null : auth
  const candidates = [
    process.env.CHROME_PATH,
    process.env.PROGRAMFILES &&
      join(process.env.PROGRAMFILES, 'Google', 'Chrome', 'Application', 'chrome.exe'),
    process.env['PROGRAMFILES(X86)'] &&
      join(process.env['PROGRAMFILES(X86)'], 'Google', 'Chrome', 'Application', 'chrome.exe'),
    chromium.executablePath(),
  ].filter(Boolean)
  const executablePath = candidates.find(existsSync)
  assert(executablePath, 'Set CHROME_PATH or install a Playwright Chromium build.')
  const browser = signedInHome ? null : await chromium.launch({ executablePath })
  try {
    const context = signedInHome?.context() ?? (await browser.newContext())
    if (!signedInHome) await context.request.get(origin + '/?token=' + encodeURIComponent(auth))
    const errors = []
    for (const [app, bridge] of Object.entries(apps)) {
      if (app === 'home' && signedInHome) {
        await checkBrowserFiles(signedInHome)
        continue
      }
      const page = await context.newPage()
      page.on('pageerror', (err) => errors.push(app + ': ' + err.message))
      page.on('response', (res) => {
        if (res.url().startsWith(origin) && res.status() >= 400)
          errors.push(app + ': ' + res.status() + ' ' + new URL(res.url()).pathname)
      })
      const ready = page
        .waitForEvent('websocket', { timeout: 15000 })
        .then((socket) => socket.waitForEvent('framereceived', { timeout: 15000 }))
      await Promise.all([
        ready,
        page.goto(origin + '/' + app + '/' + (app === 'home' ? '' : '?new=1')),
        page.waitForFunction(
          (key) => window[key] && document.querySelector('#root')?.childElementCount > 0,
          bridge,
          { timeout: 15000 },
        ),
      ]).catch((error) => {
        throw new Error(app + ': ' + [error.message, ...errors].join('\n'))
      })
      await page.evaluate(() => document.fonts.ready.then(() => true))
      if (workspace && app === 'home') await checkBrowserFiles(page)
      if (workspace && ['docs', 'sheets', 'slides', 'pdf'].includes(app))
        await checkBrowserPrinter(page, app)
      if (workspace && app === 'slides') {
        await checkBrowserShow(page, errors)
        await checkBrowserClipboard(page)
      }
      if (workspace && app === 'whiteboard') await checkBoardTransfer(page, errors)
      if (app === 'docs') await checkBrowserPrint(page)
      console.log('[web] Mounted ' + app + ' with ' + bridge + ' and live WebSocket')
      await page.close()
    }
    assert.deepEqual(errors, [])
  } finally {
    await browser?.close()
  }
}
