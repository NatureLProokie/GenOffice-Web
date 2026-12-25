import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join, sep } from 'node:path'
import { pathToFileURL } from 'node:url'
import type { BrowserDriver, Viewport } from '@genoffice/html2docx'
import { buildPreviewDocument } from './html/preview-document'

interface RenderSession {
  driver: BrowserDriver
  close(): Promise<void>
}

export interface HtmlDocxHost {
  open(viewport: Viewport): Promise<RenderSession>
  assetBaseHref?(directory: string): string
}

const VIEWPORT: Viewport = { width: 794, height: 1123, deviceScaleFactor: 2 }
const ALT_CHUNK_LIMIT = 64 * 1024 * 1024

const closeSession = async (session?: RenderSession): Promise<void> => {
  try {
    await session?.close()
  } catch (error) {
    console.warn('[html2docx] failed to close render session:', error)
  }
}

export async function renderHtmlToDocx(
  host: HtmlDocxHost,
  request: { html: string; documentPath?: string | null; altChunk?: boolean; signal?: AbortSignal },
): Promise<Uint8Array> {
  request.signal?.throwIfAborted()
  const workDir = await mkdtemp(join(tmpdir(), 'genoffice-html-docx-'))
  let session: RenderSession | undefined
  try {
    const htmlPath = join(workDir, 'input.html')
    const documentDir = request.documentPath ? dirname(request.documentPath) : null
    const baseHref = documentDir
      ? (host.assetBaseHref?.(documentDir) ?? pathToFileURL(documentDir + sep).href)
      : null
    // The BOM overrides any stale charset declaration in a decoded Word chunk.
    const html = request.altChunk ? '\ufeff' + request.html : buildPreviewDocument(request.html, baseHref)
    await writeFile(htmlPath, html, 'utf8')

    const { convertHtmlToDocx, raceWithAbort } = await import('@genoffice/html2docx')
    const timeout = AbortSignal.timeout(request.altChunk ? 120_000 : 180_000)
    const signal = request.signal ? AbortSignal.any([request.signal, timeout]) : timeout
    signal.throwIfAborted()
    const conversion = Promise.resolve().then(async () => {
      signal.throwIfAborted()
      const opened = await host.open(VIEWPORT)
      if (signal.aborted) {
        await closeSession(opened)
        signal.throwIfAborted()
      }
      session = opened
      const { docx } = await convertHtmlToDocx({ url: pathToFileURL(htmlPath).href }, opened.driver, {
        signal,
        naturalTableWidth: request.altChunk,
      })
      return docx
    })
    try {
      return await raceWithAbort(conversion, signal)
    } catch (error) {
      if (timeout.aborted && !request.signal?.aborted) throw new Error('HTML export timed out.')
      throw error
    }
  } finally {
    await closeSession(session)
    await rm(workDir, { recursive: true, force: true }).catch(() => {})
  }
}

export async function renderAltChunk(
  host: HtmlDocxHost | undefined,
  html: unknown,
  signal?: AbortSignal,
): Promise<Uint8Array | null> {
  if (!host || typeof html !== 'string' || html.length > ALT_CHUNK_LIMIT || !html.trim() || signal?.aborted)
    return null
  try {
    return await renderHtmlToDocx(host, { html, altChunk: true, signal })
  } catch (error) {
    if (!signal?.aborted) console.warn('[docs] altChunk conversion failed:', error)
    return null
  }
}
