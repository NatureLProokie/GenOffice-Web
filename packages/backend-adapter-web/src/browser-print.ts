import { existsSync, readdirSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { editorPrintSource } from './docs-print'
import { imageDpiFromBytes } from '@genoffice/pptx-render'
import type { CompressCodec, CompressPlan } from '@genoffice/backend-core/slides-picture-compress'
import type { PdfExportWindow } from '@genoffice/backend-core/slides-pdf-export'

function browserExecutable(): string | undefined {
  const windowsRoots = [
    process.env.PROGRAMFILES,
    process.env['PROGRAMFILES(X86)'],
    process.env.LOCALAPPDATA,
  ]
  const browserCache =
    process.env.PLAYWRIGHT_BROWSERS_PATH ??
    (process.env.LOCALAPPDATA ? join(process.env.LOCALAPPDATA, 'ms-playwright') : undefined)
  const cachedChromium =
    browserCache && existsSync(browserCache)
      ? readdirSync(browserCache)
          .filter((entry) => /^chromium-\d+$/.test(entry))
          .sort(
            (left, right) =>
              Number(right.slice('chromium-'.length)) - Number(left.slice('chromium-'.length)),
          )
          .flatMap((entry) => [
            join(browserCache, entry, 'chrome-win64', 'chrome.exe'),
            join(browserCache, entry, 'chrome-win', 'chrome.exe'),
            join(browserCache, entry, 'chrome-linux', 'chrome'),
          ])
      : []
  const candidates = [
    process.env.CHROME_PATH,
    chromium.executablePath(),
    ...cachedChromium,
    ...windowsRoots.flatMap((root) =>
      root
        ? [
            join(root, 'Google', 'Chrome', 'Application', 'chrome.exe'),
            join(root, 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
          ]
        : [],
    ),
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    '/usr/bin/google-chrome',
    '/usr/bin/google-chrome-stable',
    '/usr/bin/chromium',
    '/usr/bin/chromium-browser',
  ]
  return candidates.find((candidate) => candidate && existsSync(candidate))
}

export function launchNodeBrowser() {
  return chromium.launch({
    executablePath: browserExecutable(),
    headless: true,
    args: ['--no-sandbox', '--disable-dev-shm-usage'],
  })
}

export async function createNodePdfWindow(): Promise<PdfExportWindow> {
  const browser = await launchNodeBrowser()
  try {
    // The generated document's CSP blocks scripts in the slide markup. The
    // driver still needs frame callbacks for PRINT_READY_SCRIPT to settle.
    const context = await browser.newContext({ serviceWorkers: 'block' })
    await context.route('**/*', (route) => route.abort())
    const page = await context.newPage()
    return {
      loadFile: async (path) => {
        await page.setContent(await readFile(path, 'utf8'), { waitUntil: 'load' })
      },
      webContents: {
        executeJavaScript: (script) => page.evaluate(script),
        printToPDF: (options) =>
          page.pdf({
            landscape: options.landscape,
            printBackground: options.printBackground,
            preferCSSPageSize: options.preferCSSPageSize,
            width: options.pageSize.width + 'in',
            height: options.pageSize.height + 'in',
            margin: {
              top: options.margins.top + 'in',
              bottom: options.margins.bottom + 'in',
              left: options.margins.left + 'in',
              right: options.margins.right + 'in',
            },
          }),
      },
      destroy: () => browser.close(),
    }
  } catch (error) {
    await browser.close()
    throw error
  }
}

/** Decode a local image with the browser codec used by the renderer. */
export async function imageToPng(bytes: Uint8Array): Promise<Uint8Array | null> {
  const browser = await launchNodeBrowser()
  try {
    const page = await browser.newPage()
    const base64 = Buffer.from(bytes).toString('base64')
    const png = await page.evaluate(async (imageBase64) => {
      const response = await fetch('data:application/octet-stream;base64,' + imageBase64)
      const bitmap = await createImageBitmap(await response.blob())
      try {
        const canvas = document.createElement('canvas')
        canvas.width = bitmap.width
        canvas.height = bitmap.height
        const context = canvas.getContext('2d')
        if (!context) return null
        context.drawImage(bitmap, 0, 0)
        return canvas.toDataURL('image/png').split(',')[1] ?? null
      } finally {
        bitmap.close()
      }
    }, base64)
    return png ? new Uint8Array(Buffer.from(png, 'base64')) : null
  } catch {
    return null
  } finally {
    await browser.close()
  }
}

/** Create a bounded JPEG thumbnail with the standalone host's browser image decoder. */
export async function createWebImageThumbnail(
  bytes: Uint8Array,
  maxEdge: number,
): Promise<{ base64: string; mime: string } | null> {
  const browser = await launchNodeBrowser()
  try {
    const page = await browser.newPage()
    const base64 = Buffer.from(bytes).toString('base64')
    return await page.evaluate(
      async ({ imageBase64, edge }) => {
        const response = await fetch('data:application/octet-stream;base64,' + imageBase64)
        const bitmap = await createImageBitmap(await response.blob())
        try {
          if (!bitmap.width || !bitmap.height) return null
          const scale = Math.min(1, edge / Math.max(bitmap.width, bitmap.height))
          const canvas = document.createElement('canvas')
          canvas.width = Math.max(1, Math.round(bitmap.width * scale))
          canvas.height = Math.max(1, Math.round(bitmap.height * scale))
          const context = canvas.getContext('2d')
          if (!context) return null
          context.drawImage(bitmap, 0, 0, canvas.width, canvas.height)
          return {
            base64: canvas.toDataURL('image/jpeg', 0.75).split(',')[1] ?? '',
            mime: 'image/jpeg',
          }
        } finally {
          bitmap.close()
        }
      },
      { imageBase64: base64, edge: maxEdge },
    )
  } catch {
    return null
  } finally {
    await browser.close()
  }
}

/** Browser codec used by Slides compression in the standalone Node service. */
export async function createWebCompressCodec(): Promise<CompressCodec> {
  const browser = await launchNodeBrowser()
  const page = await browser.newPage()
  await page.evaluate(() => {
    const root = window as typeof window & { __genofficeCompressImages?: Map<number, ImageBitmap> }
    root.__genofficeCompressImages = new Map()
  })
  const ids = new WeakMap<Uint8Array, number>()
  let nextId = 1

  const ensureImage = async (bytes: Uint8Array): Promise<number> => {
    const found = ids.get(bytes)
    if (found !== undefined) return found
    const id = nextId++
    const base64 = Buffer.from(bytes).toString('base64')
    await page.evaluate(
      async ({ id, base64 }) => {
        const root = window as typeof window & {
          __genofficeCompressImages?: Map<number, ImageBitmap>
        }
        const response = await fetch('data:application/octet-stream;base64,' + base64)
        const bitmap = await createImageBitmap(await response.blob())
        root.__genofficeCompressImages!.set(id, bitmap)
      },
      { id, base64 },
    )
    ids.set(bytes, id)
    return id
  }

  return {
    dpi: (bytes) => imageDpiFromBytes(bytes),
    size: async (bytes) => {
      const id = await ensureImage(bytes)
      return page.evaluate((imageId) => {
        const bitmap = (
          window as typeof window & { __genofficeCompressImages: Map<number, ImageBitmap> }
        ).__genofficeCompressImages.get(imageId)
        return bitmap ? { width: bitmap.width, height: bitmap.height } : null
      }, id)
    },
    opaque: async (bytes) => {
      const id = await ensureImage(bytes)
      return page.evaluate((imageId) => {
        const bitmap = (
          window as typeof window & { __genofficeCompressImages: Map<number, ImageBitmap> }
        ).__genofficeCompressImages.get(imageId)
        if (!bitmap) return false
        const canvas = document.createElement('canvas')
        canvas.width = bitmap.width
        canvas.height = bitmap.height
        const context = canvas.getContext('2d', { willReadFrequently: true })
        if (!context) return false
        context.drawImage(bitmap, 0, 0)
        const pixels = context.getImageData(0, 0, bitmap.width, bitmap.height).data
        for (let index = 3; index < pixels.length; index += 4) {
          if (pixels[index] !== 255) return false
        }
        return pixels.length > 0
      }, id)
    },
    render: async (bytes, plan: CompressPlan, quality) => {
      const id = await ensureImage(bytes)
      const base64 = await page.evaluate(
        ({ imageId, plan, quality }) => {
          const bitmap = (
            window as typeof window & { __genofficeCompressImages: Map<number, ImageBitmap> }
          ).__genofficeCompressImages.get(imageId)
          if (!bitmap) throw new Error('Image data is unavailable.')
          const source = plan.crop ?? { x: 0, y: 0, width: bitmap.width, height: bitmap.height }
          const canvas = document.createElement('canvas')
          canvas.width = plan.size.width
          canvas.height = plan.size.height
          const context = canvas.getContext('2d')
          if (!context) throw new Error('Canvas image encoder is unavailable.')
          context.imageSmoothingEnabled = true
          context.imageSmoothingQuality = 'high'
          context.drawImage(
            bitmap,
            source.x,
            source.y,
            source.width,
            source.height,
            0,
            0,
            plan.size.width,
            plan.size.height,
          )
          return (
            canvas
              .toDataURL(
                quality === null ? 'image/png' : 'image/jpeg',
                quality === null ? undefined : quality / 100,
              )
              .split(',')[1] ?? ''
          )
        },
        { imageId: id, plan, quality },
      )
      if (!base64) throw new Error('The image encoder returned no bytes.')
      return new Uint8Array(Buffer.from(base64, 'base64'))
    },
    dispose: async () => {
      try {
        await page.evaluate(() => {
          const root = window as typeof window & {
            __genofficeCompressImages?: Map<number, ImageBitmap>
          }
          for (const image of root.__genofficeCompressImages?.values() ?? []) image.close()
          root.__genofficeCompressImages?.clear()
        })
      } finally {
        await browser.close()
      }
    },
  }
}

/** Browser rendering runs in the Node host and takes self-contained print HTML. */
export async function printHtmlPdf(
  html: string,
  pageSize?: { width: number; height: number },
  options?: {
    marginInches?: number
    scale?: number
    resourceBaseUrl?: string
    resourceHeaders?: Record<string, string>
  },
): Promise<Buffer> {
  const browser = await launchNodeBrowser()
  try {
    const context = await browser.newContext({ javaScriptEnabled: false })
    const page = await context.newPage()
    if (options?.resourceBaseUrl) {
      const source = editorPrintSource(html, options.resourceBaseUrl, options.resourceHeaders ?? {})
      await page.route('**/*', async (route) => {
        const request = route.request()
        try {
          const response = await source.respond(request.url(), request.method())
          await route.fulfill({
            status: response.status,
            headers: Object.fromEntries(response.headers.entries()),
            body: Buffer.from(await response.arrayBuffer()),
          })
        } catch {
          await route.abort().catch(() => {})
        }
      })
      await page.goto(source.url, { waitUntil: 'load' })
    } else {
      await page.setContent(html, { waitUntil: 'load' })
    }
    await page.evaluate(() => document.fonts.ready.then(() => undefined))
    return await page.pdf({
      ...(pageSize
        ? { width: pageSize.width + 'in', height: pageSize.height + 'in' }
        : { format: 'A4' as const }),
      printBackground: true,
      ...(options?.scale !== undefined ? { scale: options.scale } : {}),
      margin: {
        top: String(options?.marginInches ?? 0.6) + 'in',
        bottom: String(options?.marginInches ?? 0.6) + 'in',
        left: String(options?.marginInches ?? 0.6) + 'in',
        right: String(options?.marginInches ?? 0.6) + 'in',
      },
    })
  } finally {
    await browser.close()
  }
}

/** Reusable Node-hosted Chromium page for shared, multi-pass workbook printing. */
export async function createBrowserWorkbookPdfWindow(): Promise<{
  loadHtml(html: string): Promise<void>
  printToPDF(options: {
    landscape: boolean
    pageSize: string | { width: number; height: number }
    margins: { top: number; bottom: number; left: number; right: number }
    scale: number
    preferCSSPageSize: boolean
    printBackground: boolean
    pageRanges?: string
    displayHeaderFooter?: boolean
    headerTemplate?: string
    footerTemplate?: string
  }): Promise<Buffer>
  destroy(): Promise<void>
}> {
  const browser = await launchNodeBrowser()
  const context = await browser.newContext({ javaScriptEnabled: false })
  const page = await context.newPage()
  return {
    loadHtml: async (html) => {
      await page.setContent(html, { waitUntil: 'load' })
    },
    printToPDF: async (options) => {
      const size =
        typeof options.pageSize === 'string'
          ? { format: options.pageSize as 'A4' }
          : { width: options.pageSize.width + 'in', height: options.pageSize.height + 'in' }
      return page.pdf({
        ...size,
        landscape: options.landscape,
        printBackground: options.printBackground,
        preferCSSPageSize: options.preferCSSPageSize,
        scale: options.scale,
        pageRanges: options.pageRanges,
        margin: {
          top: options.margins.top + 'in',
          bottom: options.margins.bottom + 'in',
          left: options.margins.left + 'in',
          right: options.margins.right + 'in',
        },
        displayHeaderFooter: options.displayHeaderFooter,
        headerTemplate: options.headerTemplate,
        footerTemplate: options.footerTemplate,
      })
    },
    destroy: async () => {
      await browser.close()
    },
  }
}
