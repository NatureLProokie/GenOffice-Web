import { basename, extname } from 'node:path'
import { decodeFrame, encodeFrame } from '@genoffice/api-contract/serialize'
import {
  API_METHODS,
  toWireError,
  type ApiErrorCode,
  type ConversionResult,
} from '@genoffice/api-contract'
import type { WebBackendAdapter } from './adapter'

/** HTTP payload returned by the API adapter */
export interface HttpApiResult {
  status: number
  contentType: string
  /** binary payload (converted file) or text (JSON envelope / error) */
  body: Buffer | string
  disposition?: string
}

export const MAX_UPLOAD_BYTES = 200 * 1024 * 1024
export const MAX_RPC_BODY_BYTES = 16 * 1024 * 1024
export const HTTP_SESSION_ID_PATTERN = /^[A-Za-z0-9._~-]{1,128}$/

const ERROR_STATUS: Record<ApiErrorCode, number> = {
  'invalid-argument': 400,
  'permission-denied': 403,
  'not-found': 404,
  'not-implemented': 501,
  internal: 500,
}

function jsonError(status: number, message: string): HttpApiResult {
  return {
    status,
    contentType: 'application/json',
    body: JSON.stringify({ error: message }),
  }
}

function jsonResult(status: number, value: unknown): HttpApiResult {
  return {
    status,
    contentType: 'application/json',
    body: encodeFrame(value),
  }
}

function sanitizeName(name: string | null): string | null {
  if (!name) return null
  const base = basename(name).trim()
  if (!base || base.length > 255 || base.includes('\0') || /^[\s.]+$/.test(base)) return null
  return base
}

/** JSON RPC endpoint: POST /api/rpc with `{ method, params }` */
export async function handleRpcRequest(
  adapter: WebBackendAdapter,
  method: string,
  url: string,
  body: Buffer,
  sessionId?: string,
  signal?: AbortSignal,
): Promise<HttpApiResult> {
  const parsed = new URL(url, 'http://localhost')
  if (parsed.pathname !== '/api/rpc') return jsonError(404, 'unknown endpoint')
  if (method !== 'POST') return jsonError(405, 'POST only')
  if (body.length === 0) return jsonError(400, 'request body must carry { method, params }')
  if (body.length > MAX_RPC_BODY_BYTES) return jsonError(413, 'request body exceeds the 16MB cap')

  let request: unknown
  try {
    request = decodeFrame(body.toString('utf8'))
  } catch {
    return jsonError(400, 'request body must be valid JSON')
  }
  const req = (request && typeof request === 'object' ? request : {}) as {
    method?: unknown
    params?: unknown
  }
  if (typeof req.method !== 'string' || !req.method) {
    return jsonError(400, 'method must be a non-empty string')
  }
  if (sessionId !== undefined && !HTTP_SESSION_ID_PATTERN.test(sessionId)) {
    return jsonError(400, 'X-GenOffice-Session-ID must be 1-128 URL-safe characters')
  }

  try {
    const result = await adapter.invoke(req.method, req.params, {
      transport: 'http',
      ...(sessionId ? { sessionId } : {}),
      signal,
    })
    return jsonResult(200, { ok: true, result })
  } catch (error) {
    const payload = toWireError(error)
    return jsonResult(ERROR_STATUS[payload.code] ?? 500, { ok: false, error: payload })
  }
}

/** conversion/info upload endpoint: POST /api/convert?to=…&name=… and POST /api/info?name=… */
export async function handleConversionRequest(
  adapter: WebBackendAdapter,
  method: string,
  url: string,
  body: Buffer,
  signal?: AbortSignal,
): Promise<HttpApiResult> {
  const parsed = new URL(url, 'http://localhost')
  const name = sanitizeName(parsed.searchParams.get('name'))
  if (method !== 'POST') return jsonError(405, 'POST only')
  if (!name || extname(name) === '') {
    return jsonError(400, '?name=<file.ext> with an extension is required')
  }
  if (body.length === 0) {
    return jsonError(400, 'request body must carry the document bytes')
  }
  if (body.length > MAX_UPLOAD_BYTES) {
    return jsonError(413, 'upload exceeds the 200MB cap')
  }
  switch (parsed.pathname) {
    case '/api/convert':
      return asHttpResult(
        (await adapter.invoke(
          API_METHODS.conversionRun,
          {
            name,
            to: parsed.searchParams.get('to'),
            bytes: body,
          },
          { transport: 'http', signal },
        )) as ConversionResult,
      )
    case '/api/info':
      return asHttpResult(
        (await adapter.invoke(API_METHODS.conversionInfo, {
          name,
          bytes: body,
        })) as ConversionResult,
      )
    default:
      return jsonError(404, 'unknown endpoint; /api/convert and /api/info exist')
  }
}

function asHttpResult(result: ConversionResult): HttpApiResult {
  return {
    status: result.status,
    contentType: result.contentType,
    body:
      typeof result.body === 'string'
        ? result.body
        : Buffer.from(result.body.buffer, result.body.byteOffset, result.body.byteLength),
    ...(result.disposition ? { disposition: result.disposition } : {}),
  }
}

/** route /api/* requests to the RPC or conversion handlers */
export function handleHttpApi(
  adapter: WebBackendAdapter,
  method: string,
  url: string,
  body: Buffer,
  sessionId?: string,
  signal?: AbortSignal,
): Promise<HttpApiResult> {
  const pathname = (() => {
    try {
      return new URL(url, 'http://localhost').pathname
    } catch {
      return ''
    }
  })()
  return pathname === '/api/rpc'
    ? handleRpcRequest(adapter, method, url, body, sessionId, signal)
    : handleConversionRequest(adapter, method, url, body, signal)
}
