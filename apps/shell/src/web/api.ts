import type { IncomingMessage, ServerResponse } from 'node:http'
import type { CliRunner } from '../main/mcp/cli-runner'
import { createBackendCore } from '@genoffice/backend-core'
import {
  createWebBackend,
  handleHttpApi,
  type HttpApiHost,
  type HttpApiResult,
  type WebBackendAdapter,
} from '@genoffice/backend-adapter-web'
import { tokenValid } from './static'

/**
 * HTTP layer for the web service. Business logic (conversion, the `kb:*`
 * methods, settings) lives in backend-core; this file only validates the HTTP
 * envelope and delegates to the web adapter. Kept as a compatibility wrapper
 * around `@genoffice/backend-adapter-web` so existing call sites and tests keep
 * their shape.
 */

export type ApiResult = HttpApiResult

export interface WebApiDeps {
  runner: CliRunner
  workDir?: () => Promise<string>
}

/** the request core, separated from node:http so tests drive it directly */
export async function handleApiRequest(
  deps: WebApiDeps,
  method: string,
  url: string,
  body: Buffer,
): Promise<ApiResult> {
  const core = createBackendCore({ conversion: deps })
  return handleHttpApi(createWebBackend(core), method, url, body)
}

/** true when the path belongs to the API and was served; false → static/websocket */
export async function serveWebApi(
  req: IncomingMessage,
  res: ServerResponse,
  options: {
    token: string
    runner?: CliRunner
    backend?: WebBackendAdapter
    api: HttpApiHost
    port: number
  },
): Promise<boolean> {
  const url = req.url ?? '/'
  if (!url.startsWith('/api/')) return false
  if (!tokenValid(req, options.token, options.port)) {
    res.writeHead(401, { 'Content-Type': 'application/json' })
    res.end('{"error":"token required"}')
    return true
  }
  const adapter =
    options.backend ??
    createWebBackend(
      createBackendCore({
        conversion: {
          runner: options.runner as CliRunner,
        },
      }),
    )
  await options.api.serve(adapter, req, res)
  return true
}
