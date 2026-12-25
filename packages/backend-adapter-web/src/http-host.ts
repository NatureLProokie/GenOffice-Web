import type { IncomingMessage, ServerResponse } from 'node:http'
import type { WebBackendAdapter } from './adapter'
import {
  handleHttpApi,
  HTTP_SESSION_ID_PATTERN,
  MAX_RPC_BODY_BYTES,
  MAX_UPLOAD_BYTES,
  type HttpApiResult,
} from './http'

function readBody(
  req: IncomingMessage,
  limit: number,
): Promise<{ body: Buffer; overflow: boolean }> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = []
    let size = 0
    let overflow = false
    req.on('data', (chunk: Buffer) => {
      if (overflow) return
      size += chunk.length
      if (size > limit) {
        overflow = true
        return
      }
      chunks.push(chunk)
    })
    req.on('end', () => resolve({ body: Buffer.concat(chunks), overflow }))
    req.on('error', reject)
  })
}

function send(res: ServerResponse, result: HttpApiResult): void {
  const headers: Record<string, string> = { 'Content-Type': result.contentType }
  if (result.disposition) headers['Content-Disposition'] = result.disposition
  res.writeHead(result.status, headers)
  res.end(result.body)
}

/** One per listening host. Hosts check origin and token before dispatching here. */
export class HttpApiHost {
  private readonly sessions = new Map<string, AbortController>()
  private closed = false

  private release(id: string): void {
    const controller = this.sessions.get(id)
    this.sessions.delete(id)
    controller?.abort()
  }

  close(): void {
    this.closed = true
    for (const id of this.sessions.keys()) this.release(id)
  }

  async serve(
    adapter: WebBackendAdapter,
    req: IncomingMessage,
    res: ServerResponse,
  ): Promise<void> {
    const url = req.url ?? '/'
    const path = new URL(url, 'http://localhost').pathname
    const sessionId = req.headers['x-genoffice-session-id']
    const error = (status: number, message: string) =>
      send(res, {
        status,
        contentType: 'application/json',
        body: JSON.stringify({ error: message }),
      })
    if (
      sessionId !== undefined &&
      (typeof sessionId !== 'string' || !HTTP_SESSION_ID_PATTERN.test(sessionId))
    ) {
      return error(400, 'X-GenOffice-Session-ID must be 1-128 URL-safe characters')
    }
    if (req.method === 'DELETE' && path === '/api/session') {
      if (!sessionId) return error(400, 'X-GenOffice-Session-ID required')
      this.release(sessionId)
      res.writeHead(204).end()
      return
    }
    if (req.method !== 'POST') return error(405, 'POST only')
    const rpc = path === '/api/rpc'
    const { body, overflow } = await readBody(req, rpc ? MAX_RPC_BODY_BYTES : MAX_UPLOAD_BYTES)
    if (overflow)
      return error(413, rpc ? 'request body exceeds the 16MB cap' : 'upload exceeds the 200MB cap')
    if (this.closed) return error(503, 'Server closing')
    let controller: AbortController | undefined
    if (rpc && sessionId) {
      controller = this.sessions.get(sessionId)
      if (!controller) {
        controller = new AbortController()
        this.sessions.set(sessionId, controller)
      }
    }
    // An upload owns its background editor. A session RPC can outlive a
    // single HTTP response, so only disconnects during upload jobs cancel it.
    if (!rpc) {
      const upload = new AbortController()
      const cancel = () => upload.abort()
      if (res.destroyed) return
      res.once('close', cancel)
      try {
        const result = await handleHttpApi(adapter, req.method, url, body, undefined, upload.signal)
        if (!res.destroyed) send(res, result)
      } finally {
        res.off('close', cancel)
      }
      return
    }
    send(res, await handleHttpApi(adapter, req.method, url, body, sessionId, controller?.signal))
  }
}
