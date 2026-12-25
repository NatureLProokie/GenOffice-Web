import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { isIP } from 'node:net'
import { basename, extname, dirname, isAbsolute, join, resolve, sep } from 'node:path'
import { homedir } from 'node:os'
import { randomBytes, randomUUID, timingSafeEqual } from 'node:crypto'
import { WebSocketServer, type WebSocket } from 'ws'
import { decodeFrame, encodeFrame } from '@genoffice/api-contract/serialize'
import {
  HOME_CHANNELS,
  type ApiContext,
  type ApiDialogContext,
  type BackendCoreLike,
} from '@genoffice/api-contract'
import { readLazyMedia } from '@genoffice/backend-core/docx-lazy-media'
import { appForPath as appOfPath } from '@genoffice/backend-core/app-routing'
import { browserEditorHost } from './navigation'
import { workspaceFiles } from './workspace-files'
import { createWebBackend, type WebBackendAdapter } from './adapter'
import { HttpApiHost } from './http-host'
import type { HttpApiResult } from './http'
import { injectIntoHtml } from './static-html'
import { isDocsPrintRequest } from './docs-print'
import { SCHEME_REWRITES, rewriteIn, rewriteOut } from './schemes'

/**
 * Standalone pure-Node web host: serves the same built renderer bundles and
 * browser bridge protocol the Electron web mode does, without Electron. The
 * browser talks WebSocket frames to backend-core; Home settings, file library,
 * account login and the HTTP API all run here.
 */
export interface StandaloneWebServerOptions {
  core: BackendCoreLike
  /** First root is the current default document directory. */
  fileRoots?: () => readonly string[]
  /** Browser sessions authenticated by the local account gateway. */
  workspaceAccounts?: boolean
  staticRoots: Record<string, string>
  preloadsDir: string
  /** Public host accepted in HTTP/WebSocket Host and Origin headers. */
  host?: string
  /** Network interface to bind; defaults to host. */
  listenHost?: string
  port?: number
  /** Port seen by the browser when the listening port is published separately. */
  publicPort?: number
  token?: string
  renderHeadlessExport?: (request: WebHeadlessExportRequest) => Promise<void>
}

type HeadlessExport = NonNullable<ApiContext['headlessExport']>

export interface WebHeadlessExportRequest {
  url: string
  cookie: { name: string; value: string }
  signal: AbortSignal
  completion: Promise<void>
}

export interface StandaloneWebServerHandle {
  server: Server
  wss: WebSocketServer
  host: string
  port: number
  token: string
  url: string
  localUrl: string
  broadcast(channel: string, payload?: unknown): void
  exportDocument(
    editor: HeadlessExport['editor'],
    input: string,
    output: string,
    signal?: AbortSignal,
    format?: HeadlessExport['format'],
  ): Promise<void>
  close(): Promise<void>
}

interface HeadlessExportJob extends HeadlessExport {
  input: string
  signal: AbortSignal
  finish(error?: Error): void
}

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

const TEXT_EXTS = new Set(['.html', '.js', '.mjs', '.css', '.json', '.map', '.svg'])

function tokenCookieName(port: number): string {
  return `genoffice_web_token_${port}`
}

function tokensEqual(given: string | null, expected: string): boolean {
  if (!given) return false
  const a = Buffer.from(given)
  const b = Buffer.from(expected)
  return a.length === b.length && timingSafeEqual(a, b)
}

function tokenValid(req: IncomingMessage, token: string, port: number): boolean {
  const url = new URL(req.url ?? '/', 'http://localhost')
  if (tokensEqual(url.searchParams.get('token'), token)) return true
  const cookieName = tokenCookieName(port)
  const cookies = req.headers.cookie ?? ''
  for (const pair of cookies.split(/;\s*/)) {
    const eq = pair.indexOf('=')
    if (eq <= 0) continue
    if (pair.slice(0, eq) === cookieName && tokensEqual(pair.slice(eq + 1), token)) return true
  }
  const auth = req.headers.authorization
  return auth === `Bearer ${token}`
}

function tokenCookieHeader(req: IncomingMessage, token: string, port: number): string | null {
  const url = new URL(req.url ?? '/', 'http://localhost')
  if (!tokensEqual(url.searchParams.get('token'), token)) return null
  return `${tokenCookieName(port)}=${token}; Path=/; HttpOnly; SameSite=Strict`
}

function addressForUrl(host: string): string {
  if (host === '0.0.0.0') return '127.0.0.1'
  if (host === '::') return '[::1]'
  return isIP(host) === 6 ? '[' + host + ']' : host.toLowerCase()
}

const LOOPBACK_NAMES = new Set(['localhost', '127.0.0.1', '[::1]'])

function requestPort(
  req: IncomingMessage,
  advertised: { host: string; port: number },
  listening: { host: string; port: number },
): number | null {
  const host = req.headers.host
  if (!host || /[\s\/\\@?#]/.test(host) || host.length > 255) return null
  let parsed: URL
  try {
    parsed = new URL(`http://${host}`)
  } catch {
    return null
  }
  const port = Number(parsed.port || 80)
  const allowed = (endpoint: typeof advertised) =>
    endpoint.port === port &&
    (endpoint.host === parsed.hostname || LOOPBACK_NAMES.has(parsed.hostname))
  if (!allowed(advertised) && !allowed(listening)) return null
  const origin = req.headers.origin
  if (!origin) return port
  try {
    const originUrl = new URL(origin)
    if (originUrl.protocol !== 'http:' && originUrl.protocol !== 'https:') return null
    return originUrl.host === parsed.host ? port : null
  } catch {
    return null
  }
}

function rewriteText(app: string, text: string): string {
  const rules = SCHEME_REWRITES[app]
  if (!rules) return text
  let out = text
  for (const [scheme, prefix] of rules) out = out.split(scheme).join(prefix)
  return out
}

function sendStaticFile(
  res: ServerResponse,
  file: string,
  app: string,
  reqHost: string,
  files: boolean,
  accounts: boolean,
): void {
  const ext = extname(file).toLowerCase()
  const mime = MIME[ext] ?? 'application/octet-stream'
  let body: string | Buffer = TEXT_EXTS.has(ext) ? readFileSync(file, 'utf8') : readFileSync(file)
  if (TEXT_EXTS.has(ext) && SCHEME_REWRITES[app]) body = rewriteText(app, body as string)
  if (ext === '.html') {
    const injection = `<script src="/__web/client.js"${files ? ' data-workspace' : ''}${accounts ? ' data-accounts' : ''}></script><script src="/__web/preload-${app}.js"></script>`
    body = injectIntoHtml(body as string, injection, reqHost)
  }
  res.writeHead(200, {
    'Content-Type': mime,
    'Cache-Control': TEXT_EXTS.has(ext) ? 'no-store' : 'public, max-age=3600',
  })
  res.end(body)
}

function safeResolve(root: string, rest: string): string | null {
  let decoded: string
  try {
    decoded = decodeURIComponent(rest)
  } catch {
    return null
  }
  if (decoded.includes('\0')) return null
  const base = resolve(root)
  const target = resolve(base, '.' + (decoded.startsWith('/') ? decoded : '/' + decoded))
  if (target !== base && !target.startsWith(base + sep)) return null
  return target
}

function httpApiError(status: number, error: string): HttpApiResult {
  return { status, contentType: 'application/json', body: JSON.stringify({ error }) }
}

export async function startStandaloneWebServer(
  options: StandaloneWebServerOptions,
): Promise<StandaloneWebServerHandle> {
  const core = options.core
  const adapter: WebBackendAdapter = createWebBackend(core)
  const api = new HttpApiHost()
  const token = options.token ?? randomBytes(24).toString('hex')
  const host = options.host ?? '127.0.0.1'
  const listenHost = options.listenHost ?? host
  const publicHost = addressForUrl(host)
  const localHost = addressForUrl(listenHost)
  const publicPort = options.publicPort
  if (
    publicPort !== undefined &&
    (!Number.isInteger(publicPort) || publicPort < 1 || publicPort > 65535)
  ) {
    throw new Error('The public Web port must be an integer from 1 to 65535.')
  }
  const roots = options.staticRoots
  const files = options.fileRoots && workspaceFiles(options.fileRoots)
  let boundPort = options.port ?? 0
  const handoffs = new Map<string, { bytes: Buffer; timer: ReturnType<typeof setTimeout> }>()
  let handoffBytesTotal = 0
  const pendingExportJobs = new Map<string, HeadlessExportJob>()
  const exportJobs = new Set<AbortController>()

  const exportDocument: StandaloneWebServerHandle['exportDocument'] = async (
    editor,
    input,
    output,
    parentSignal,
    format = 'pdf',
  ) => {
    if (!options.renderHeadlessExport || !roots[editor])
      throw new Error('Editor renderer is unavailable.')
    if (exportJobs.size >= 2) throw new Error('Editor renderer is busy.')
    const controller = new AbortController()
    const signal = AbortSignal.any([
      controller.signal,
      AbortSignal.timeout(45_000),
      ...(parentSignal ? [parentSignal] : []),
    ])
    signal.throwIfAborted()
    let done!: () => void
    let reject!: (error: unknown) => void
    const completion = new Promise<void>((resolve, onError) => {
      done = resolve
      reject = onError
    })
    // The editor may disconnect while the Chromium driver is still navigating.
    void completion.catch(() => {})
    const abort = () => reject(signal.reason)
    signal.addEventListener('abort', abort, { once: true })
    const ticket = randomUUID()
    let taken = false
    pendingExportJobs.set(ticket, {
      editor,
      format,
      input: resolve(input),
      outputPath: resolve(output),
      signal,
      takeOutputPath() {
        if (taken || signal.aborted) return null
        taken = true
        return this.outputPath
      },
      finish: (error) =>
        error
          ? reject(error)
          : taken
            ? done()
            : reject(new Error('Editor did not claim the export job.')),
    })
    exportJobs.add(controller)
    try {
      const url = new URL('/' + editor + '/', `http://${localHost}:${boundPort}`)
      url.searchParams.set('exportJob', ticket)
      await options.renderHeadlessExport({
        url: url.href,
        cookie: { name: tokenCookieName(boundPort), value: token },
        signal,
        completion,
      })
      await completion
    } finally {
      controller.abort()
      signal.removeEventListener('abort', abort)
      pendingExportJobs.delete(ticket)
      exportJobs.delete(controller)
    }
  }

  const dropHandoff = (handoffToken: string): void => {
    const entry = handoffs.get(handoffToken)
    if (!entry) return
    clearTimeout(entry.timer)
    handoffs.delete(handoffToken)
    handoffBytesTotal -= entry.bytes.length
  }

  const createHandoff = (data: Uint8Array): string => {
    const bytes = Buffer.from(data.buffer, data.byteOffset, data.byteLength)
    while (handoffs.size >= 8 || handoffBytesTotal + bytes.length > 1024 * 1024 * 1024) {
      const oldest = handoffs.keys().next()
      if (oldest.done) break
      dropHandoff(oldest.value)
    }
    const handoffToken = randomUUID()
    const timer = setTimeout(() => dropHandoff(handoffToken), 60_000)
    timer.unref?.()
    handoffs.set(handoffToken, { bytes, timer })
    handoffBytesTotal += bytes.length
    return 'genoffice-docx-media://handoff/' + handoffToken
  }

  const allowedPort = (req: IncomingMessage) =>
    requestPort(
      req,
      { host: publicHost, port: publicPort ?? boundPort },
      { host: localHost, port: boundPort },
    )

  const handleHttp = async (req: IncomingMessage, res: ServerResponse): Promise<void> => {
    const port = allowedPort(req)
    if (port === null) {
      res.writeHead(403, { 'Content-Type': 'text/plain' })
      res.end('cross-origin request refused')
      return
    }
    const url = new URL(req.url ?? '/', 'http://localhost')
    if (url.pathname === '/health') {
      res.writeHead(200, { 'Content-Type': 'application/json' })
      res.end(
        JSON.stringify({ status: 'ok', mode: 'standalone', methods: adapter.methods().length }),
      )
      return
    }
    if (!tokenValid(req, token, port)) {
      res.writeHead(401, { 'Content-Type': 'text/html; charset=utf-8' })
      res.end(
        '<!doctype html><meta charset="utf-8"><title>GenOffice Web</title>' +
          '<p style="font-family:sans-serif">This GenOffice web service requires its access token. ' +
          'Open the URL printed at startup (it includes <code>?token=…</code>).</p>',
      )
      return
    }
    const setCookie = tokenCookieHeader(req, token, port)
    if (setCookie) res.setHeader('Set-Cookie', setCookie)
    if (files && url.pathname === '/__files') return files.handle(req, res, url)
    if (url.pathname.startsWith('/__media://handoff/')) {
      const handoffToken = url.pathname.slice('/__media://handoff/'.length)
      const entry = handoffs.get(handoffToken)
      if (!entry) {
        res.writeHead(404)
        res.end()
        return
      }
      dropHandoff(handoffToken)
      res.writeHead(200, {
        'Content-Type': 'application/octet-stream',
        'Content-Length': String(entry.bytes.length),
        'Cache-Control': 'no-store',
      })
      res.end(entry.bytes)
      return
    }
    if (url.pathname.startsWith('/__media://')) {
      const rest = url.pathname.slice('/__media://'.length)
      const media = await readLazyMedia(`genoffice-docx-media://${rest}`)
      if (!media) {
        res.writeHead(404)
        res.end()
        return
      }
      res.writeHead(200, {
        'Content-Type': media.mime,
        'Content-Length': String(media.body.byteLength),
        'Cache-Control': 'no-store',
      })
      res.end(Buffer.from(media.body))
      return
    }
    if (url.pathname.startsWith('/__mdasset://')) {
      let target: string
      try {
        target = decodeURIComponent(
          new URL('md-asset://' + url.pathname.slice('/__mdasset://'.length)).pathname,
        )
      } catch {
        res.writeHead(400)
        res.end()
        return
      }
      if (/^\/[a-zA-Z]:\//.test(target)) target = target.slice(1)
      const asset = (await options.core.invoke('markdown:read-asset', target)) as {
        bytes: Uint8Array
        mime: string
      } | null
      res.writeHead(
        asset ? 200 : 404,
        asset ? { 'Content-Type': asset.mime, 'Cache-Control': 'no-store' } : {},
      )
      res.end(asset ? Buffer.from(asset.bytes) : undefined)
      return
    }
    if (url.pathname.startsWith('/__mdremote:///')) {
      let remoteUrl: string
      try {
        remoteUrl = decodeURIComponent(url.pathname.slice('/__mdremote:///'.length))
      } catch {
        res.writeHead(400)
        res.end()
        return
      }
      if (!/^https?:\/\//i.test(remoteUrl)) {
        res.writeHead(400)
        res.end()
        return
      }
      const image = (await options.core.invoke('markdown:read-remote-image', remoteUrl)) as {
        base64: string
        mime: string
      } | null
      res.writeHead(
        image ? 200 : 404,
        image ? { 'Content-Type': image.mime, 'X-Content-Type-Options': 'nosniff' } : {},
      )
      res.end(image ? Buffer.from(image.base64, 'base64') : undefined)
      return
    }
    if (url.pathname.startsWith('/__htmlasset://')) {
      let target: string
      try {
        target = decodeURIComponent(
          new URL('html-asset://' + url.pathname.slice('/__htmlasset://'.length)).pathname,
        )
      } catch {
        res.writeHead(400)
        res.end()
        return
      }
      if (/^\/[a-zA-Z]:\//.test(target)) target = target.slice(1)
      const asset = (await options.core.invoke('html:read-asset', {
        path: target,
        accept: req.headers.accept ?? '*/*',
      })) as { status: number; bytes?: Uint8Array; mime?: string }
      res.writeHead(
        asset.status,
        asset.status === 200
          ? {
              'Content-Type': asset.mime ?? 'application/octet-stream',
              'Cache-Control': 'no-store',
              'X-Content-Type-Options': 'nosniff',
            }
          : {},
      )
      res.end(asset.status === 200 && asset.bytes ? Buffer.from(asset.bytes) : undefined)
      return
    }
    if (url.pathname.startsWith('/__preview://')) {
      const match = /^\/__preview:\/\/view-(\d+)\//.exec(url.pathname)
      const preview = match
        ? ((await options.core.invoke('html:read-preview', Number(match[1]))) as {
            bytes?: Uint8Array
          } | null)
        : null
      res.writeHead(
        preview?.bytes ? 200 : 404,
        preview?.bytes
          ? {
              'Content-Type': 'text/html; charset=utf-8',
              'Cache-Control': 'no-store',
              'X-Content-Type-Options': 'nosniff',
            }
          : {},
      )
      res.end(
        preview?.bytes
          ? rewriteText('html', Buffer.from(preview.bytes).toString('utf8'))
          : undefined,
      )
      return
    }
    if (url.pathname.startsWith('/api/')) {
      await api.serve(adapter, req, res)
      return
    }
    if (url.searchParams.has('token')) {
      const clean = new URL(url.toString())
      clean.searchParams.delete('token')
      res.writeHead(302, { Location: `${clean.pathname}${clean.search}` })
      res.end()
      return
    }
    if (url.pathname.startsWith('/__web/')) {
      const name = url.pathname.slice('/__web/'.length)
      if (!/^[\w-]+\.js$/.test(name)) {
        res.writeHead(404)
        res.end()
        return
      }
      const file = join(options.preloadsDir, name)
      if (existsSync(file)) {
        res.writeHead(200, {
          'Content-Type': 'text/javascript; charset=utf-8',
          'Cache-Control': 'no-store',
        })
        res.end(readFileSync(file))
      } else {
        res.writeHead(404)
        res.end('web client bundle missing; run tools/build-web-preloads.mjs')
      }
      return
    }
    if (url.pathname === '/' || url.pathname === '') {
      res.writeHead(302, { Location: `/home/${url.search}` })
      res.end()
      return
    }
    const mount = /^\/([a-z]+)(\/.*)?$/.exec(url.pathname)
    if (mount) {
      const app = mount[1]
      const root = roots[app]
      if (root) {
        const rest = mount[2] ?? '/'
        const file = safeResolve(root, rest === '/' || rest === '' ? '/index.html' : rest)
        if (file && existsSync(file) && statSync(file).isFile()) {
          sendStaticFile(res, file, app, req.headers.host ?? `127.0.0.1:${boundPort}`, !!files, !!options.workspaceAccounts)
          return
        }
        if (rest === '/' || rest === '') {
          res.writeHead(404, { 'Content-Type': 'text/plain' })
          res.end(`renderer for "${app}" is not built`)
          return
        }
      }
    }
    res.writeHead(404, { 'Content-Type': 'text/plain' })
    res.end('not found')
  }

  const server = createServer((req, res) => {
    void handleHttp(req, res).catch((err) => {
      console.error('[web] request failed:', err)
      if (!res.headersSent) {
        res.writeHead(500, { 'Content-Type': 'text/plain' })
        res.end('internal error')
      }
    })
  })

  const wss = new WebSocketServer({ noServer: true, maxPayload: 272 * 1024 * 1024 })
  let nextTabId = 1

  const sendFrame = (ws: WebSocket, frame: unknown): void => {
    if (ws.readyState === ws.OPEN) ws.send(encodeFrame(frame))
  }
  const broadcast = (channel: string, payload?: unknown): void => {
    const args = payload === undefined ? [] : [payload]
    for (const client of wss.clients) sendFrame(client, { t: 'event', channel, args })
  }

  const dispatch = async (
    ws: WebSocket,
    app: string,
    channel: string,
    rawArgs: unknown[],
    tabId: number,
    signal: AbortSignal,
    requestUrl: string,
    dialog: ApiDialogContext,
    headlessExport?: HeadlessExport,
  ): Promise<unknown> => {
    const openUrl = (url: string) => {
      if (!headlessExport) sendFrame(ws, { t: 'open-url', url })
    }
    const isHome = app === 'home'
    switch (channel) {
      case 'tabs:list':
        return [{ id: 'home', kind: 'home', title: 'Home', closable: false, active: true }]
      case 'tabs:activate':
      case 'tabs:close':
      case 'tabs:show-menu':
      case 'tabs:show-new-menu':
      case 'tabs:show-tab-menu':
      case 'tabs:show-app-menu':
      case 'tabs:detach':
      case 'tabs:dock-torn-window':
      case 'tabs:end-torn-drag':
      case 'tabs:reorder':
        return undefined
      case 'tabs:tear-off':
        return false
      case 'win:new': {
        const openPath = typeof rawArgs[0] === 'string' && rawArgs[0] !== '' ? rawArgs[0] : null
        const target = openPath ? (appOfPath(openPath) ?? app) : app
        openUrl(`/${target}/?${openPath ? `path=${encodeURIComponent(openPath)}` : 'new=1'}`)
        return undefined
      }
      case 'docs:collect-print-garbage':
        return undefined
      case 'docs:printers':
        return []
      case 'win:list':
        return []
      case 'win:focus':
        return undefined
      case HOME_CHANNELS.openHelp:
        openUrl('/home/?mode=help')
        return undefined
      case 'ai:open-model-settings':
        if (isHome) {
          sendFrame(ws, {
            t: 'event',
            channel: HOME_CHANNELS.openSettings,
            args: [{ section: 'aiModel' }],
          })
        } else openUrl('/home/?settings=aiModel')
        return undefined
      case 'ai:open-skills-settings':
        if (isHome) {
          sendFrame(ws, {
            t: 'event',
            channel: HOME_CHANNELS.openSettings,
            args: [{ section: 'skills' }],
          })
        } else openUrl('/home/?settings=skills')
        return undefined
      case HOME_CHANNELS.revealPath:
        return null
      default:
        break
    }
    if (channel.startsWith('pdf:') && !adapter.has(channel)) {
      const electronOnly = new Set([
        'pdf:printers',
        'pdf:print',
        'pdf:print-file',
        'pdf:printer-duplex',
        'pdf:print-imposed',
        'pdf:printer-options',
        'pdf:sign',
        'pdf:verify-signature',
        'pdf:close-save-result',
        'pdf:save-as-flow',
      ])
      if (electronOnly.has(channel)) {
        if (channel === 'pdf:printers' || channel === 'pdf:printer-options') return []
        if (channel === 'pdf:printer-duplex') return null
        if (channel === 'pdf:verify-signature')
          return { ok: false, error: 'PDF signature verification is unavailable in this host.' }
        return { ok: false, error: 'The ' + channel + ' operation is unavailable in the web host.' }
      }
    }
    if (!adapter.has(channel)) throw new Error(`No handler for "${channel}"`)
    const params = rawArgs.length <= 1 ? rawArgs[0] : rawArgs
    const inbound = isDocsPrintRequest(channel) ? params : rewriteIn(app, params)
    const value = await adapter.invoke(channel, inbound, {
      transport: 'web',
      senderId: tabId,
      signal,
      headlessExport,
      meta: { url: requestUrl },
      handoffBytes: createHandoff,
      editor: browserEditorHost(openUrl),
      openFile: async (filePath) => {
        if (headlessExport) return false
        const target = appOfPath(filePath)
        if (target) {
          openUrl('/' + target + '/?path=' + encodeURIComponent(filePath))
        } else {
          const bytes = new Uint8Array(await readFile(filePath))
          sendFrame(ws, {
            t: 'download-url',
            url: createHandoff(bytes).replace('genoffice-docx-media://', '/__media://'),
            name: basename(filePath),
          })
        }
        return true
      },
      openExternal: async (externalUrl) => {
        openUrl(externalUrl)
      },
      dialog,
      emit: (eventChannel, payload) =>
        sendFrame(ws, {
          t: 'event',
          channel: eventChannel,
          args: [rewriteOut(app, payload)],
        }),
      broadcast,
    })
    return rewriteOut(app, value)
  }

  wss.on('connection', (ws: WebSocket, req: IncomingMessage) => {
    const connection = new AbortController()
    const tabId = nextTabId++
    const parsed = new URL(req.url ?? '/', 'http://localhost')
    const app = parsed.pathname.split('/')[1] || 'home'
    const ticket = parsed.searchParams.get('exportJob')
    const job = ticket ? pendingExportJobs.get(ticket) : undefined
    if (ticket !== null && (!job || job.editor !== app || job.signal.aborted)) {
      ws.close(1008, 'Unknown export job')
      return
    }
    if (ticket && job) pendingExportJobs.delete(ticket)
    const requestUrl = job
      ? '/' + app + '/?path=' + encodeURIComponent(job.input)
      : (req.url ?? '/')
    const abortJob = () => ws.terminate()
    job?.signal.addEventListener('abort', abortJob, { once: true })
    let nextDialogId = 1
    const pendingDialogs = new Map<number, (result: Record<string, unknown>) => void>()
    const requestDialog = (
      kind: 'open' | 'save' | 'message',
      options: Record<string, unknown>,
    ): Promise<Record<string, unknown>> =>
      job
        ? Promise.resolve({ canceled: true })
        : new Promise((resolvePromise) => {
            const id = nextDialogId++
            pendingDialogs.set(id, resolvePromise)
            sendFrame(ws, {
              t: 'event',
              channel: 'web:dialog',
              args: [{ id, options: { ...options, kind } }],
            })
          })
    const dialog: ApiDialogContext = {
      showOpenDialog: async (options) => {
        const picker =
          !job && !options?.properties?.includes('openDirectory')
            ? files?.begin(options?.filters)
            : undefined
        const result = await requestDialog('open', { ...options, picker: picker?.key }).finally(
          () => picker?.close(),
        )
        return {
          canceled: result.canceled !== false,
          filePaths: Array.isArray(result.filePaths)
            ? result.filePaths.filter((path): path is string => typeof path === 'string')
            : [],
        }
      },
      showSaveDialog: async (options) => {
        const result = await requestDialog('save', { ...options })
        const filePath = typeof result.filePath === 'string' ? result.filePath : undefined
        return { canceled: result.canceled !== false, ...(filePath ? { filePath } : {}) }
      },
      showMessageBox: async (options) => {
        const result = await requestDialog('message', { ...options })
        return {
          response: typeof result.response === 'number' ? result.response : (options.cancelId ?? 0),
          checkboxChecked: result.checkboxChecked === true,
        }
      },
    }
    ws.on('message', (data: Buffer) => {
      let frame: Record<string, unknown>
      try {
        frame = decodeFrame<Record<string, unknown>>(data.toString('utf8'))
      } catch {
        return
      }
      const id = Number(frame.id)
      if (frame.t === 'invoke' && typeof frame.channel === 'string') {
        const args = Array.isArray(frame.args) ? frame.args : []
        void dispatch(
          ws,
          app,
          frame.channel,
          args,
          tabId,
          connection.signal,
          requestUrl,
          dialog,
          job,
        )
          .then((value) => sendFrame(ws, { t: 'reply', id, ok: true, value }))
          .catch((err) =>
            sendFrame(ws, {
              t: 'reply',
              id,
              ok: false,
              error: err instanceof Error ? err.message : String(err),
            }),
          )
      } else if (frame.t === 'send' && typeof frame.channel === 'string') {
        const args = Array.isArray(frame.args) ? frame.args : []
        if (job && frame.channel === app + ':headless-export-done') {
          const report = args[0] as { ok?: unknown; error?: unknown } | undefined
          job.finish(
            report?.ok === true
              ? undefined
              : new Error(
                  typeof report?.error === 'string' ? report.error : 'Editor export failed.',
                ),
          )
          return
        }
        void dispatch(
          ws,
          app,
          frame.channel,
          args,
          tabId,
          connection.signal,
          requestUrl,
          dialog,
          job,
        ).catch((error) => {
          if (!connection.signal.aborted)
            console.error('[web] send handler failed:', frame.channel, error)
        })
      } else if (frame.t === 'dialog-response' && Number.isFinite(Number(frame.id))) {
        const id = Number(frame.id)
        const resolveDialog = pendingDialogs.get(id)
        if (resolveDialog) {
          pendingDialogs.delete(id)
          resolveDialog(
            frame.result !== null && typeof frame.result === 'object'
              ? (frame.result as Record<string, unknown>)
              : { canceled: true },
          )
        }
      } else if (frame.t === 'dialog-list' && typeof frame.dir === 'string') {
        const entries = (() => {
          try {
            const exts = Array.isArray(frame.exts)
              ? (frame.exts as string[]).map((e) => e.toLowerCase())
              : []
            const directory = resolve(frame.dir as string)
            const downloadable = options
              .fileRoots?.()
              .some(
                (root) => directory === resolve(root) || directory.startsWith(resolve(root) + sep),
              )
            return readdirSync(directory, { withFileTypes: true })
              .filter((d) => {
                if (d.isDirectory()) return true
                if (!d.isFile() || exts.length === 0) return d.isFile()
                return exts.includes(extname(d.name).slice(1).toLowerCase())
              })
              .map((d) => ({
                name: d.name,
                dir: d.isDirectory(),
                downloadable: downloadable && !d.name.startsWith('.'),
              }))
          } catch {
            return []
          }
        })()
        sendFrame(ws, { t: 'dialog-list-reply', id, entries })
      } else if (frame.t === 'dialog-start-dirs') {
        const requested = typeof frame.defaultPath === 'string' ? frame.defaultPath : ''
        const preferred =
          requested && isAbsolute(requested)
            ? existsSync(requested) && statSync(requested).isDirectory()
              ? requested
              : dirname(requested)
            : ''
        const dirs = [preferred, ...(options.fileRoots?.() ?? []), homedir(), process.cwd()].filter(
          (dir, index, all) =>
            !!dir && all.indexOf(dir) === index && existsSync(dir) && statSync(dir).isDirectory(),
        )
        sendFrame(ws, { t: 'dialog-start-dirs-reply', id, dirs })
      } else if (frame.t === 'dialog-validate') {
        const selected = typeof frame.path === 'string' ? frame.path : ''
        const kind = frame.kind === 'save' ? 'save' : 'open'
        let validPath: string | null = null
        if (selected && isAbsolute(selected)) {
          try {
            if (kind === 'open' && statSync(selected).isFile()) validPath = selected
            if (kind === 'save' && statSync(dirname(selected)).isDirectory()) validPath = selected
          } catch {
            validPath = null
          }
        }
        sendFrame(ws, { t: 'dialog-validate-reply', id, path: validPath })
      }
    })
    const close = () => {
      connection.abort()
      job?.signal.removeEventListener('abort', abortJob)
      job?.finish(new Error('Background editor disconnected.'))
      for (const resolveDialog of pendingDialogs.values()) resolveDialog({ canceled: true })
      pendingDialogs.clear()
    }
    ws.on('close', close)
    ws.on('error', close)
  })

  server.on('upgrade', (req, socket, head) => {
    const port = allowedPort(req)
    if (port === null || !tokenValid(req, token, port)) {
      socket.write('HTTP/1.1 401 Unauthorized\r\n\r\n')
      socket.destroy()
      return
    }
    wss.handleUpgrade(req, socket, head, (ws) => wss.emit('connection', ws, req))
  })

  await new Promise<void>((resolvePromise, reject) => {
    server.once('error', reject)
    server.listen(boundPort, listenHost, () => {
      server.removeListener('error', reject)
      resolvePromise()
    })
  })
  const address = server.address()
  boundPort = typeof address === 'object' && address ? address.port : boundPort

  return {
    server,
    wss,
    host,
    broadcast,
    port: boundPort,
    token,
    url: `http://${publicHost}:${publicPort ?? boundPort}`,
    localUrl: `http://${localHost}:${boundPort}`,
    exportDocument,
    close: () =>
      new Promise<void>((resolvePromise) => {
        for (const job of exportJobs) job.abort()
        for (const handoffToken of handoffs.keys()) dropHandoff(handoffToken)
        api.close()
        for (const client of wss.clients) client.terminate()
        wss.close()
        server.close(() => resolvePromise())
      }),
  }
}
