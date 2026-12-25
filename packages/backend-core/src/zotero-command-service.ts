import { randomUUID } from 'node:crypto'
import type {
  ApiContext,
  ZoteroCommandResult,
  ZoteroRendererResponse,
} from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { rendererStateKey } from './renderer-state-key'
import { ZoteroWireClient, type ZoteroWireRequest } from './zotero-wire'

export interface ZoteroCommandClient {
  run(
    command: string,
    handleRequest: (request: ZoteroWireRequest) => Promise<unknown>,
  ): Promise<void>
  close(): void
}

export function registerZoteroCommandService(
  core: BackendCore,
  options: { createClient?: () => ZoteroCommandClient; timeoutMs?: number } = {},
): void {
  const active = new Set<string>()
  const pending = new Map<string, { owner: string; finish(error?: Error, value?: unknown): void }>()

  core.register('zotero:respond', (response: ZoteroRendererResponse, context) => {
    if (!response || typeof response.requestId !== 'string' || typeof response.ok !== 'boolean')
      return
    const waiter = pending.get(response.requestId)
    if (!waiter || waiter.owner !== rendererStateKey(context)) return
    waiter.finish(
      response.ok ? undefined : new Error(response.error || 'Zotero document operation failed'),
      response.result,
    )
  })

  core.register('zotero:command', async (command, context): Promise<ZoteroCommandResult> => {
    if (
      typeof command !== 'string' ||
      !/^(addEditCitation|addEditBibliography|refresh|setDocPrefs|removeCodes)$/.test(command)
    )
      return { ok: false, errorCode: 'unsupported-command', error: 'Unsupported Zotero command' }
    const owner = rendererStateKey(context)
    if (!owner || !context.emit)
      return {
        ok: false,
        errorCode: 'operation-failed',
        error: 'A live document connection is required',
      }
    if (active.has(owner))
      return {
        ok: false,
        errorCode: 'operation-failed',
        error: 'A Zotero operation is already running',
      }
    if (context.signal?.aborted)
      return { ok: false, errorCode: 'operation-failed', error: 'The document was closed' }
    active.add(owner)
    let client: ZoteroCommandClient | undefined
    let rejectClosed: (error: Error) => void = () => {}
    const closed = new Promise<never>((_resolve, reject) => {
      rejectClosed = reject
    })
    const abort = () => {
      rejectClosed(new Error('The document was closed'))
      client?.close()
    }
    context.signal?.addEventListener('abort', abort, { once: true })
    try {
      client = options.createClient?.() ?? new ZoteroWireClient()
      await Promise.race([
        client.run(command, (request) => requestRenderer(context, owner, request)),
        closed,
      ])
      return { ok: true }
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      return {
        ok: false,
        errorCode: /ECONNREFUSED/.test(message) ? 'connection-refused' : 'operation-failed',
        error: message,
      }
    } finally {
      context.signal?.removeEventListener('abort', abort)
      client?.close()
      for (const waiter of pending.values())
        if (waiter.owner === owner) waiter.finish(new Error('The Zotero operation ended'))
      active.delete(owner)
    }
  })

  function requestRenderer(
    context: ApiContext,
    owner: string,
    request: ZoteroWireRequest,
  ): Promise<unknown> {
    return new Promise((resolve, reject) => {
      const requestId = randomUUID()
      const timer = setTimeout(
        () => finish(new Error(`Timed out handling ${request.command}`)),
        options.timeoutMs ?? 600_000,
      )
      function finish(error?: Error, value?: unknown): void {
        clearTimeout(timer)
        pending.delete(requestId)
        if (error) reject(error)
        else resolve(value)
      }
      pending.set(requestId, { owner, finish })
      try {
        context.emit!('zotero:request', { requestId, ...request })
      } catch (error) {
        finish(error instanceof Error ? error : new Error(String(error)))
      }
    })
  }
}
