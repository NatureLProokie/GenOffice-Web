import { app } from 'electron'
import { existsSync, readFileSync, statSync } from 'node:fs'
import { join, extname } from 'node:path'
import type { IncomingMessage, ServerResponse } from 'node:http'
import { resolveRendererFile } from '@genoffice/electron-utils'
import { readLazyMedia } from '../../../docs/src/main/lazy-media'
import { takeHandoff } from '../../../docs/src/main/byte-handoff'
import { serveMarkdownAsset, serveMarkdownRemoteAsset } from '../../../markdown/src/main/markdown-main'
import { serveHtmlAsset, previewEntryFor } from '../../../html/src/main/html-main'
import { buildPreviewDocument } from '../../../html/src/main/preview-document'
import { SCHEME_REWRITES } from './schemes'
import { injectIntoHtml } from '@genoffice/backend-adapter-web/static-html'
export { injectIntoHtml } from '@genoffice/backend-adapter-web/static-html'

/**
 * Static front end for the web mode: the seven editor renderers are the exact
 * bundles electron-vite builds for the packaged app, served over HTTP. Two
 * serve-time adjustments keep them browser-native without touching their
 * sources:
 *
 *  - the per-app custom media schemes (genoffice-docx-media, md-asset,
 *    html-preview, html-asset) are not fetchable from a browser page; the
 *    scheme names are rewritten to same-origin paths (__media, __mdasset,
 *    __preview, __htmlasset) wherever the literal appears, and HTTP routes map
 *    them back onto the very same main-process handlers.
 *  - index.html gets the web bridge client and the app's preload bundle
 *    injected before the renderer module.
 */

export type RendererRoots = Record<string, string>

export function webRendererRoots(): RendererRoots {
  const names = ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html', 'whiteboard']
  const roots: RendererRoots = {}
  for (const name of names) {
    roots[name] = app.isPackaged
      ? join(process.resourcesPath, 'modules', name, 'renderer')
      : join(app.getAppPath(), '..', name, 'out', 'renderer')
  }
  // the shell's own renderer (Home + Settings) is the browser home page
  roots.home = join(app.getAppPath(), 'out', 'renderer')
  return roots
}

/** literal scheme name → same-origin path prefix; order matters (longest first) */
const MIME: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.ico': 'image/x-icon',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.wasm': 'application/wasm',
  '.map': 'application/json',
}

const REWRITTEN_APPS = new Set(Object.keys(SCHEME_REWRITES))

/** extensions served as text (and therefore scheme-rewritten); everything
 *  else is bytes — fonts corrupted badly through a utf8 round trip (OTS
 *  misaligned table) */
const TEXT_EXTS = new Set(['.html', '.js', '.mjs', '.css', '.json', '.map', '.svg'])

/** build in a root directory the client bundles live in (see tools/build-web-preloads.mjs) */
export function webBundleDir(): string {
  return app.isPackaged
    ? join(process.resourcesPath, 'web-preloads')
    : join(__dirname, '..', '..', 'web-preloads')
}

function rewriteText(app: string, text: string): string {
  const rules = SCHEME_REWRITES[app]
  if (!rules) return text
  let out = text
  for (const [scheme, prefix] of rules) out = out.split(scheme).join(prefix)
  return out
}

const injectionFor = (app: string): string =>
  `<script src="/__web/client.js"></script><script src="/__web/preload-${app}.js"></script>`

function serveFile(res: ServerResponse, file: string, app: string, reqHost: string): void {
  const ext = extname(file).toLowerCase()
  const mime = MIME[ext] ?? 'application/octet-stream'
  const asText = TEXT_EXTS.has(ext)
  let body: string | Buffer = asText ? readFileSync(file, 'utf8') : readFileSync(file)
  const rewritten = asText && REWRITTEN_APPS.has(app)
  if (rewritten) body = rewriteText(app, body as string)
  if (ext === '.html') {
    body = injectIntoHtml(body as string, injectionFor(app), reqHost)
  }
  res.writeHead(200, {
    'Content-Type': mime,
    // rewritten files must revalidate; binaries are content-hashed by Vite
    'Cache-Control': rewritten ? 'no-store' : 'public, max-age=3600',
  })
  res.end(body)
}

// ---- web-mode media routes (mapped back onto the original handlers) ----

function sendResponse(res: ServerResponse, response: Response): Promise<void> {
  const headers: Record<string, string> = {}
  response.headers.forEach((value, key) => {
    headers[key] = value
  })
  res.writeHead(response.status, headers)
  if (response.body) {
    return response.arrayBuffer().then((buf) => {
      res.end(Buffer.from(buf))
    })
  }
  res.end()
  return Promise.resolve()
}

/** GET /__media://<hash>/<partPath> → docs embedded media (lazy zip reads).
 *  <handoff>/<uuid> shapes are one-shot document-byte transfers the renderer
 *  received inside an IPC reply — strings through the bridge skip the static
 *  rewrite, so the route maps them back onto the same handoff table. */
async function serveDocsMedia(res: ServerResponse, pathname: string): Promise<boolean> {
  const rest = pathname.replace(/^\/__media:\/\//, '')
  if (rest === pathname) return false
  const schemeUrl = `genoffice-docx-media://${rest}`
  const handed = takeHandoff(schemeUrl)
  if (handed) {
    // same-origin only: the bridge delivered this URL to the page that owns
    // the bytes, so no CORS carve-out is wanted
    res.writeHead(200, {
      'Content-Type': 'application/octet-stream',
      'Content-Length': String(handed.byteLength),
    })
    res.end(handed)
    return true
  }
  const media = await readLazyMedia(schemeUrl)
  if (!media) {
    res.writeHead(404)
    res.end()
    return true
  }
  res.writeHead(200, { 'Content-Type': media.mime, 'Cache-Control': 'no-store' })
  res.end(Buffer.from(media.body))
  return true
}

/** GET /__mdasset://<absolute path> → images next to an open markdown note */
async function serveMarkdownMedia(res: ServerResponse, pathname: string): Promise<boolean> {
  if (pathname.startsWith('/__mdremote:///')) {
    await sendResponse(res, await serveMarkdownRemoteAsset(pathname.replace('/__mdremote', 'md-remote')))
    return true
  }
  const rest = pathname.replace(/^\/__mdasset:\/\//, '')
  if (rest === pathname) return false
  await sendResponse(res, await serveMarkdownAsset(`md-asset://${rest}`))
  return true
}

/** GET /__htmlasset://local/<encoded path> → assets next to an open html file.
 *  The scheme's fixed `local` host survives the rewrite, so it stays in rest. */
async function serveHtmlMedia(res: ServerResponse, pathname: string): Promise<boolean> {
  const rest = pathname.replace(/^\/__htmlasset:\/\//, '')
  if (rest === pathname) return false
  await sendResponse(res, await serveHtmlAsset(`html-asset://${rest}`))
  return true
}

/** GET /__preview://view-<wcId>/… → the html app's sandboxed preview document */
function servePreview(res: ServerResponse, pathname: string): boolean {
  const match = /^\/__preview:\/\/view-(\d+)\//.exec(pathname)
  if (!match) return false
  const entry = previewEntryFor(Number(match[1]))
  const doc = entry
    ? buildPreviewDocument(entry.text, entry.baseHref)
    : '<!doctype html><title>preview gone</title>'
  res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store' })
  res.end(rewriteText('html', doc))
  return true
}

// ---- auth ----

import { timingSafeEqual } from 'node:crypto'

/** the cookie name carries the port: cookies ignore ports, so a shared
 *  `genoffice_web_token` would leak between two services on 127.0.0.1:* */
export function tokenCookieName(port: number): string {
  return `genoffice_web_token_${port}`
}

/** constant-time compare; equal-length guard keeps timingSafeEqual happy */
function tokensEqual(given: string | null, expected: string): boolean {
  if (!given) return false
  const a = Buffer.from(given)
  const b = Buffer.from(expected)
  return a.length === b.length && timingSafeEqual(a, b)
}

export function tokenValid(req: IncomingMessage, token: string, port: number): boolean {
  const url = new URL(req.url ?? '/', 'http://localhost')
  if (tokensEqual(url.searchParams.get('token'), token)) return true
  const cookieName = tokenCookieName(port)
  const cookies = req.headers.cookie ?? ''
  for (const pair of cookies.split(/;\s*/)) {
    const eq = pair.indexOf('=')
    if (eq <= 0) continue
    if (pair.slice(0, eq) === cookieName && tokensEqual(pair.slice(eq + 1), token)) return true
  }
  return false
}

export function tokenCookieHeader(
  req: IncomingMessage,
  token: string,
  port: number,
): string | null {
  const url = new URL(req.url ?? '/', 'http://localhost')
  if (!tokensEqual(url.searchParams.get('token'), token)) return null
  return `${tokenCookieName(port)}=${token}; Path=/; HttpOnly; SameSite=Strict`
}

/**
 * DNS-rebinding / cross-site guard, applied to every HTTP request and the
 * WebSocket upgrade. Origin equality with the Host header is not enough — a
 * rebound `evil.com:8931` sends both as evil.com — so the Host header itself
 * must name a host this server is actually reachable on: the bound host (when
 * specific) or a loopback name, always with the bound port. An Origin, when
 * present, must still equal the Host (a cross-site page announcing itself is
 * refused regardless).
 */
export function originHostOk(req: IncomingMessage, bound: { host: string; port: number }): boolean {
  const host = req.headers.host
  if (!host || host.includes('\0') || host.length > 255) return false
  let parsed: URL
  try {
    parsed = new URL(`http://${host}`)
  } catch {
    return false
  }
  const port = Number(parsed.port)
  if (!Number.isInteger(port) || port !== bound.port) return false
  const wildcard = bound.host === '0.0.0.0' || bound.host === '::'
  const hostname = parsed.hostname.toLowerCase()
  const boundHost = bound.host.toLowerCase()
  // loopback names always work; a concrete --web-host adds itself. A wildcard
  // binding stays loopback-only in this check on purpose: LAN clients reach
  // the service through a concrete interface address, and passing that as
  // --web-host is what allows their Host header through.
  const allowed = new Set(['localhost', '127.0.0.1', '[::1]', '::1'])
  if (!wildcard) allowed.add(boundHost)
  if (!allowed.has(hostname)) return false
  const origin = req.headers.origin
  if (!origin) return true
  let originUrl: URL
  try {
    originUrl = new URL(origin)
  } catch {
    return false
  }
  if (originUrl.protocol !== 'http:' && originUrl.protocol !== 'https:') return false
  return originUrl.host === host
}

function unauthorized(res: ServerResponse): void {
  res.writeHead(401, { 'Content-Type': 'text/html; charset=utf-8' })
  res.end(
    '<!doctype html><meta charset="utf-8"><title>GenOffice Web</title>' +
      '<p style="font-family:sans-serif">This GenOffice web service requires its access token. ' +
      'Open the URL the app printed at startup (it includes <code>?token=…</code>).</p>',
  )
}

// ---- launcher ----

/** one request: static bundles, media routes, launcher; returns false when the
 *  path belongs to something else (the WebSocket upgrade) */
export async function serveWebStatic(
  req: IncomingMessage,
  res: ServerResponse,
  options: { roots: RendererRoots; token: string; port: number },
): Promise<boolean> {
  if (!tokenValid(req, options.token, options.port)) {
    unauthorized(res)
    return true
  }
  const setCookie = tokenCookieHeader(req, options.token, options.port)
  if (setCookie) res.setHeader('Set-Cookie', setCookie)

  const url = new URL(req.url ?? '/', 'http://localhost')
  // the printed URL carries ?token=…; once the cookie is set, bounce to the
  // token-less form so the secret never lands in history or the Referer
  if (url.searchParams.has('token')) {
    const clean = new URL(url.toString())
    clean.searchParams.delete('token')
    res.writeHead(302, { Location: `${clean.pathname}${clean.search}` })
    res.end()
    return true
  }
  const pathname = decodeURIComponent(url.pathname)

  if (pathname === '/' || pathname === '') {
    // the browser home page is the shell renderer mounted at /home/ (same UI as
    // the desktop Home tab + Settings); keep its query (?settings=, ?mode=help)
    res.writeHead(302, { Location: `/home/${url.search}` })
    res.end()
    return true
  }

  const reqHost = req.headers.host ?? '127.0.0.1'
  const media = await serveDocsMedia(res, pathname)
  if (media) return true
  if (await serveMarkdownMedia(res, pathname)) return true
  if (await serveHtmlMedia(res, pathname)) return true
  if (servePreview(res, pathname)) return true

  if (pathname.startsWith('/__web/')) {
    const name = pathname.slice('/__web/'.length)
    if (!/^[\w-]+\.js$/.test(name)) {
      res.writeHead(404)
      res.end()
      return true
    }
    const file = join(webBundleDir(), name)
    if (!existsSync(file)) {
      res.writeHead(404, { 'Content-Type': 'text/plain' })
      res.end('web client bundle missing; run tools/build-web-preloads.mjs')
      return true
    }
    res.writeHead(200, {
      'Content-Type': 'text/javascript; charset=utf-8',
      'Cache-Control': 'no-store',
    })
    res.end(readFileSync(file))
    return true
  }

  const mount = /^\/([a-z]+)(\/.*)?$/.exec(pathname)
  if (mount) {
    const appName = mount[1]
    // a known app whose renderer is missing still answers with the build hint
    const root = options.roots[appName] ?? join(app.getAppPath(), '..', appName, 'out', 'renderer')
    const rest = mount[2] ?? '/'
    if (rest === '/' || rest === '') {
      const index = join(root, 'index.html')
      if (existsSync(index)) {
        serveFile(res, index, appName, reqHost)
        return true
      }
      res.writeHead(404, { 'Content-Type': 'text/plain' })
      res.end(`renderer for "${appName}" is not built; run npm run build -w @genoffice/${appName}`)
      return true
    }
    const schemeUrl = `http://${appName}${rest}`
    const file = resolveRendererFile(new Map(Object.entries(options.roots)), schemeUrl)
    if (file && existsSync(file) && statSync(file).isFile()) {
      serveFile(res, file, appName, reqHost)
      return true
    }
  }

  res.writeHead(404, { 'Content-Type': 'text/plain' })
  res.end('not found')
  return true
}
