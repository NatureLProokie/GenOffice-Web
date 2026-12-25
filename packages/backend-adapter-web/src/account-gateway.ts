import { randomBytes } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createServer, request, type IncomingMessage, type ServerResponse } from 'node:http'
import { Readable, type Duplex } from 'node:stream'
import { pipeline } from 'node:stream/promises'
import type { WorkspaceMember } from '@genoffice/api-contract'
import {
  AccountError,
  sessionHash,
  sessionSeconds,
  type Form,
  type WorkspaceAccounts,
} from '@genoffice/backend-core/workspace-accounts'

function errorResponse(res: ServerResponse, err: unknown) {
  if (res.headersSent) {
    res.destroy()
    return
  }
  const known = err instanceof AccountError
  if (!known)
    console.error('[accounts] request failed', (err as NodeJS.ErrnoException)?.code ?? 'unknown')
  res.writeHead(known ? err.status : 503, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
  })
  res.end(JSON.stringify({ error: known ? err.message : '服务暂时不可用，请稍后重试。' }))
}
async function json(req: IncomingMessage, limit = 32768): Promise<Form> {
  if (!/^application\/json(?:;|$)/i.test(req.headers['content-type'] ?? ''))
    throw new AccountError(415, '请提交 JSON 数据。')
  const chunks: Buffer[] = []
  let size = 0
  for await (const chunk of req) {
    size += chunk.length
    if (size > limit) throw new AccountError(413, '请求内容过长。')
    chunks.push(chunk)
  }
  try {
    const body = JSON.parse(Buffer.concat(chunks).toString('utf8'))
    if (body && typeof body === 'object' && !Array.isArray(body)) return body
  } catch {}
  throw new AccountError(400, '请求格式不正确。')
}

// The backend of each workspace only gets a short-lived internal capability.
// No workspace receives the shared upstream credential or chooses its destination.
async function aiBridge(db: WorkspaceAccounts, identities: Map<string, number>) {
  const proxy = createServer((req, res) => {
    const run = async () => {
      const id = identities.get(req.headers.authorization ?? '')
      if (!id || req.method !== 'POST' || req.url !== '/v1/chat/completions')
        throw new AccountError(403, '请使用共享模型接口。')
      const body = await json(req, 32 * 1024 * 1024)
      const { key, model, base } = await db.reserveRequest(id)
      const abort = new AbortController()
      res.on('close', () => abort.abort())
      const remote = await fetch(base + '/chat/completions', {
        method: 'POST',
        redirect: 'error',
        signal: AbortSignal.any([abort.signal, AbortSignal.timeout(300000)]),
        headers: {
          'Content-Type': 'application/json',
          ...(key ? { Authorization: 'Bearer ' + key } : {}),
        },
        body: JSON.stringify({ ...body, model }),
      })
      if (!remote.ok || !remote.body) {
        await remote.body?.cancel()
        throw new AccountError(502, `共享模型服务返回 ${remote.status}，请联系管理员检查配置。`)
      }
      res.writeHead(200, {
        'content-type': remote.headers.get('content-type') ?? 'application/json',
      })
      await pipeline(Readable.fromWeb(remote.body as import('node:stream/web').ReadableStream), res)
    }
    void run().catch((err) => errorResponse(res, err))
  })
  await new Promise<void>((resolve, reject) =>
    proxy.once('error', reject).listen(0, '127.0.0.1', resolve),
  )
  return (proxy.address() as import('node:net').AddressInfo).port
}

type Worker = {
  token: string
  aiToken: string
  ready: Promise<number>
  complete: (port: number) => void
  last: number
  stopping?: Promise<void>
  stopped?: () => void
}
export async function startAccountGateway(db: WorkspaceAccounts, dir: string) {
  const publicPort = Number(process.env.GENOFFICE_WEB_PUBLIC_PORT ?? 8931)
  const hosts = new Set(
    ['localhost', '127.0.0.1', '[::1]'].map(
      (host) => host + (publicPort === 80 ? '' : ':' + publicPort),
    ),
  )
  const cookie = 'genoffice_session_' + publicPort
  function check(req: IncomingMessage, ws = false) {
    const { host, origin } = req.headers
    if (
      !host ||
      !hosts.has(host) ||
      ((ws || origin || (req.method !== 'GET' && req.method !== 'HEAD')) &&
        origin !== 'http://' + host)
    )
      throw new AccountError(403, '请求来源无效。')
    const value = req.headers.cookie
      ?.split(/;\s*/)
      .find((pair) => pair.startsWith(cookie + '='))
      ?.slice(cookie.length + 1)
    return value && /^[0-9a-f]{64}$/.test(value) ? sessionHash(value) : ''
  }
  const workers = new Map<number, Worker>()
  const identities = new Map<string, number>()
  const aiPort = await aiBridge(db, identities)
  const links = new Map<Duplex, { id: number; digest: string }>()
  function disconnect(match: (session: { id: number; digest: string }) => boolean) {
    for (const [socket, session] of links) if (match(session)) socket.destroy()
  }
  function stop(id: number) {
    const worker = workers.get(id)
    if (!worker || worker.stopping) return
    worker.stopping = new Promise<void>((resolve) => {
      worker.stopped = resolve
    })
    identities.delete('Bearer ' + worker.aiToken)
    process.send?.({ type: 'stop', id })
  }
  process.on('message', ({ id, port }: { id: number; port: number }) => {
    const worker = workers.get(id)
    if (!worker) return
    if (!port) {
      identities.delete('Bearer ' + worker.aiToken)
      workers.delete(id)
      worker.stopped?.()
      disconnect((session) => session.id === id)
    }
    worker.complete(port)
  })
  setInterval(() => {
    const active = new Set<number>()
    for (const { id, digest } of links.values()) {
      active.add(id)
      void db
        .identify(digest)
        .then((user) => {
          if (!user) disconnect((s) => s.digest === digest)
        })
        .catch(() => disconnect((s) => s.digest === digest))
    }
    for (const [id, worker] of workers)
      if (!active.has(id) && Date.now() - worker.last > 15 * 60_000) stop(id)
  }, 30000).unref()
  async function connect(user: WorkspaceMember) {
    const id = user.id
    let worker = workers.get(id)
    if (worker?.stopping) {
      await worker.stopping
      worker = workers.get(id)
    }
    if (!worker) {
      let complete!: (port: number) => void
      const ready = new Promise<number>((resolve) => {
        complete = resolve
      })
      const token = randomBytes(32).toString('hex'),
        aiToken = randomBytes(32).toString('hex')
      worker = { token, aiToken, ready, complete, last: Date.now() }
      workers.set(id, worker)
      identities.set('Bearer ' + aiToken, id)
      const timer = setTimeout(() => {
        complete(0)
        stop(id)
      }, 25000)
      void ready.then(() => clearTimeout(timer))
      const { model } = await db.status(user)
      process.send?.({
        type: 'start',
        id,
        email: user.email,
        role: user.role,
        token,
        aiToken,
        aiPort,
        model,
      })
    }
    worker.last = Date.now()
    const port = await worker.ready
    if (!port || worker.stopping) throw new AccountError(503, '工作区正在重新启动，请刷新页面。')
    return { port, token: worker.token }
  }

  const attempts = new Map<string, { count: number; until: number }>()
  function rateLimit(req: IncomingMessage) {
    const addr = req.socket.remoteAddress ?? ''
    let window = attempts.get(addr)
    if (!window || window.until < Date.now()) {
      window = { until: Date.now() + 60000, count: 0 }
      attempts.set(addr, window)
    }
    if (++window.count > 30) throw new AccountError(429, '请求过于频繁，请稍后再试。')
  }
  async function api(
    req: IncomingMessage,
    res: ServerResponse,
    action: string,
    digest: string,
    user: WorkspaceMember | null,
  ) {
    const write = req.method === 'POST'
    if (req.method === 'GET' && action === 'session') return db.status(user)
    const setCookie = (token: string) =>
      res.setHeader(
        'Set-Cookie',
        `${cookie}=${token}; HttpOnly; SameSite=Strict; Path=/; Max-Age=${token ? sessionSeconds : 0}`,
      )
    if (write && action === 'logout') {
      if (digest) await db.logout(digest)
      disconnect((s) => s.digest === digest)
      setCookie('')
      return { ok: true }
    }
    if (write && (action === 'setup' || action === 'register' || action === 'login')) {
      rateLimit(req)
      const input = await json(req)
      const id = action === 'login' ? await db.authenticate(input) : await db.create(input, action)
      setCookie(await db.session(id, digest))
      disconnect((s) => s.digest === digest)
      return { ok: true }
    }
    if (!user) throw new AccountError(401, '请登录。')
    if (write && action === 'password') {
      rateLimit(req)
      await db.changePassword(user, await json(req))
      disconnect((s) => s.id === user.id)
      setCookie('')
      return { ok: true }
    }
    if (user.role !== 'admin') throw new AccountError(403, '仅管理员可操作。')
    if (req.method === 'GET' && action === 'admin') return db.admin()
    if (write) {
      const input = await json(req)
      if (action === 'invite') await db.create(input, 'invite')
      else if (action === 'member') {
        const id = await db.editMember(input)
        if (!input.enabled) {
          disconnect((s) => s.id === id)
          stop(id)
        }
      } else if (action === 'policy') {
        await db.policy(input)
        process.send?.({ type: 'model', model: (await db.status(user)).model })
      } else throw new AccountError(404, '接口不存在。')
      return db.admin()
    }
    throw new AccountError(405, '请求方式不正确。')
  }

  const assets = new Map(
    [
      ['/account.js', 'text/javascript'],
      ['/account.css', 'text/css'],
    ].map(
      ([name, mime]) => [name!, { mime: mime!, body: readFileSync(join(dir, name!)) }] as const,
    ),
  )
  const html =
    '<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>GenOffice · 账号</title><link rel="stylesheet" href="/account.css"></head><body><div id="root"></div><script defer src="/account.js"></script></body></html>'
  async function serve(req: IncomingMessage, res: ServerResponse) {
    const url = new URL(req.url ?? '/', 'http://localhost')
    const path = url.pathname
    res.setHeader('Cache-Control', 'no-store')
    res.setHeader('X-Content-Type-Options', 'nosniff')
    if (path === '/health') {
      await db.status(null)
      res.end('{"status":"ok"}')
      return
    }
    const digest = check(req)
    const asset = assets.get(path)
    if (asset) {
      res.writeHead(200, { 'content-type': asset.mime + '; charset=utf-8' })
      res.end(asset.body)
      return
    }
    const user = await db.identify(digest)
    if (path.startsWith('/__account/')) {
      const data = await api(req, res, path.slice('/__account/'.length), digest, user)
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' })
      res.end(JSON.stringify(data))
      return
    }
    if (path === '/account' || path === '/login') {
      res.writeHead(200, {
        'Content-Type': 'text/html; charset=utf-8',
        'Content-Security-Policy':
          "default-src 'self'; frame-ancestors 'none'; object-src 'none'; base-uri 'none'",
      })
      res.end(html)
      return
    }
    if (!user) {
      if (
        req.method === 'GET' &&
        (req.headers['sec-fetch-mode'] === 'navigate' ||
          req.headers.accept?.includes('text/html') ||
          path === '/')
      ) {
        res.writeHead(303, { location: '/login' })
        res.end()
        return
      }
      throw new AccountError(401, '请登录。')
    }
    const worker = await connect(user)
    const headers = { ...req.headers, authorization: 'Bearer ' + worker.token, connection: 'close' }
    delete headers.cookie
    delete headers.upgrade
    const upstream = request(
      { host: '127.0.0.1', port: worker.port, path: req.url, method: req.method, headers },
      (response) => {
        delete response.headers['set-cookie']
        res.writeHead(response.statusCode ?? 502, {
          ...response.headers,
          'cache-control': 'private, no-store',
        })
        response.pipe(res)
        response.on('error', () => res.destroy())
      },
    )
    res.on('close', () => upstream.destroy())
    upstream.on('error', (err) => errorResponse(res, err))
    req.pipe(upstream)
  }
  const server = createServer((req, res) => {
    void serve(req, res).catch((err) => errorResponse(res, err))
  })

  async function upgrade(req: IncomingMessage, socket: Duplex, head: Buffer) {
    const digest = check(req, true)
    const user = await db.identify(digest)
    if (!user || req.headers.upgrade?.toLowerCase() !== 'websocket') return socket.destroy()
    const worker = await connect(user)
    if (socket.destroyed || !(await db.identify(digest))) return socket.destroy()
    links.set(socket, { id: user.id, digest })
    const headers = { ...req.headers, authorization: 'Bearer ' + worker.token }
    delete headers.cookie
    const upstream = request({ host: '127.0.0.1', port: worker.port, path: req.url, headers })
    socket.once('close', () => {
      links.delete(socket)
      upstream.destroy()
    })
    upstream.once('error', () => socket.destroy())
    upstream.once('response', (response) => {
      response.destroy()
      socket.destroy()
    })
    upstream.once('upgrade', (res, remote, extra) => {
      if (socket.destroyed) return remote.destroy()
      const lines = ['HTTP/1.1 101 Switching Protocols']
      for (let i = 0; i < res.rawHeaders.length; i += 2)
        lines.push(res.rawHeaders[i] + ': ' + res.rawHeaders[i + 1])
      socket.write(lines.join('\r\n') + '\r\n\r\n')
      if (extra.length) socket.write(extra)
      if (head.length) remote.write(head)
      remote.on('error', () => socket.destroy())
      remote.on('close', () => socket.destroy())
      socket.on('close', () => remote.destroy())
      socket.pipe(remote).pipe(socket)
    })
    upstream.end()
  }
  server.on('upgrade', (req, socket, head) => {
    socket.on('error', () => socket.destroy())
    void upgrade(req, socket, head).catch(() => socket.destroy())
  })
  server.listen(8931, '0.0.0.0', () => console.log('[accounts] GenOffice Web is ready'))
}
