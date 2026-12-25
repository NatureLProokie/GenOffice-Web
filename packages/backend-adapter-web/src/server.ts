import { createServer, type IncomingMessage, type Server } from 'node:http'
import { randomBytes } from 'node:crypto'
import type { BackendCoreLike } from '@genoffice/api-contract'
import { createWebBackend } from './adapter'
import { HttpApiHost } from './http-host'

/**
 * Standalone pure-Node service entry: backend-core + web adapter with no
 * Electron dependency, so the same backend can run in a container or on a
 * build machine. Serves /health, /api/rpc, /api/convert and /api/info with
 * token authentication on every API route.
 */

export interface BackendHttpServerConfig {
  host?: string
  /** 0 picks a free port (handy in tests) */
  port?: number
  token?: string
}

export interface BackendHttpServerHandle {
  server: Server
  host: string
  port: number
  token: string
  url: string
  close(): Promise<void>
}

function tokenMatches(req: IncomingMessage, url: URL, token: string): boolean {
  const auth = req.headers.authorization
  if (auth === `Bearer ${token}`) return true
  if (url.searchParams.get('token') === token) return true
  return false
}

export async function startBackendHttpServer(
  core: BackendCoreLike,
  config: BackendHttpServerConfig = {},
): Promise<BackendHttpServerHandle> {
  const adapter = createWebBackend(core)
  const api = new HttpApiHost()
  const token = config.token ?? randomBytes(24).toString('hex')
  const host = config.host ?? '127.0.0.1'

  const server = createServer((req, res) => {
    void (async () => {
      const url = new URL(req.url ?? '/', 'http://localhost')
      if (url.pathname === '/health') {
        res.writeHead(200, { 'Content-Type': 'application/json' })
        res.end(JSON.stringify({ status: 'ok', methods: adapter.methods().length }))
        return
      }
      if (!url.pathname.startsWith('/api/')) {
        res.writeHead(404, { 'Content-Type': 'application/json' })
        res.end('{"error":"not found"}')
        return
      }
      if (!tokenMatches(req, url, token)) {
        res.writeHead(401, { 'Content-Type': 'application/json' })
        res.end('{"error":"token required"}')
        return
      }
      await api.serve(adapter, req, res)
    })().catch((err) => {
      console.error('[backend] request failed:', err)
      if (!res.headersSent) {
        res.writeHead(500, { 'Content-Type': 'application/json' })
        res.end('{"error":"internal error"}')
      }
    })
  })

  await new Promise<void>((resolve, reject) => {
    server.once('error', reject)
    server.listen(config.port ?? 0, host, () => {
      server.removeListener('error', reject)
      resolve()
    })
  })
  const address = server.address()
  const port = typeof address === 'object' && address ? address.port : (config.port ?? 0)

  return {
    server,
    host,
    port,
    token,
    url: `http://${host}:${port}`,
    close: () => {
      api.close()
      return new Promise<void>((resolve) => server.close(() => resolve()))
    },
  }
}
