import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { ApiContext } from '@genoffice/api-contract'
import { streamForProvider } from '@genoffice/ai-provider'
import { BackendCore } from '../src/core'
import { registerAiProviderService } from '../src/ai-provider-service'

vi.mock('@genoffice/ai-provider', async (importOriginal) => ({
  ...(await importOriginal<typeof import('@genoffice/ai-provider')>()),
  streamForProvider: vi.fn(),
}))
vi.mock('@genoffice/ai-provider/trace', () => ({ startAiTrace: () => undefined }))

const request = {
  requestId: 'same-request',
  settings: { provider: 'openai', providers: { openai: { apiKey: 'test', model: 'test' } } },
  system: '',
  messages: [],
}
let core: BackendCore
let pending: Array<{ signal: AbortSignal; finish: () => void }>

beforeEach(() => {
  core = new BackendCore()
  registerAiProviderService(core, { settingsPath: 'unused-ai-stream-settings.json' })
  pending = []
  vi.mocked(streamForProvider).mockImplementation(
    async (_provider, _config, _system, _messages, _tools, _tokens, callbacks) =>
      new Promise<void>((resolve, reject) => {
        const signal = callbacks.signal!
        const onAbort = () => {
          signal.removeEventListener('abort', onAbort)
          reject(new Error('aborted'))
        }
        pending.push({
          signal,
          finish: () => {
            signal.removeEventListener('abort', onAbort)
            resolve()
          },
        })
        if (signal.aborted) onAbort()
        else signal.addEventListener('abort', onAbort, { once: true })
      }),
  )
})
afterEach(() => {
  for (const stream of pending) stream.finish()
  vi.clearAllMocks()
})

describe('shared AI stream ownership', () => {
  it('isolates HTTP sessions that use the same request ID', async () => {
    const a: ApiContext = { transport: 'http', sessionId: 'client-a' }
    const b: ApiContext = { transport: 'http', sessionId: 'client-b' }
    const first = core.invoke('ai:stream', request, a)
    const second = core.invoke('ai:stream', request, b)
    expect(pending).toHaveLength(2)
    await core.invoke('ai:stream-cancel', request.requestId, { transport: 'http' })
    expect(pending.every((stream) => !stream.signal.aborted)).toBe(true)
    await core.invoke('ai:stream-cancel', request.requestId, a)
    expect(pending[0].signal.aborted).toBe(true)
    expect(pending[1].signal.aborted).toBe(false)
    await first
    await core.invoke('ai:stream-cancel', [request.requestId], b)
    expect(pending[1].signal.aborted).toBe(true)
    await second
  })

  it('isolates equal numeric renderer IDs across Electron and Web', async () => {
    const desktop: ApiContext = { transport: 'electron', senderId: 7 }
    const web: ApiContext = { transport: 'web', senderId: 7 }
    const first = core.invoke('ai:stream', request, desktop)
    const second = core.invoke('ai:stream', request, web)
    expect(pending).toHaveLength(2)
    await core.invoke('ai:stream-cancel', request.requestId, web)
    expect(pending[0].signal.aborted).toBe(false)
    expect(pending[1].signal.aborted).toBe(true)
    pending[0].finish()
    await Promise.all([first, second])
  })

  it('rejects a duplicate without losing the active stream cancellation handle', async () => {
    const chunks: unknown[] = []
    const context: ApiContext = {
      transport: 'web',
      senderId: 8,
      emit: (_channel, chunk) => chunks.push(chunk),
    }
    const first = core.invoke('ai:stream', request, context)
    await core.invoke('ai:stream', request, context)
    expect(pending).toHaveLength(1)
    expect(chunks).toContainEqual({
      requestId: request.requestId,
      type: 'error',
      error: 'An AI stream with this request ID is already active.',
    })
    await core.invoke('ai:stream-cancel', request.requestId, context)
    expect(pending[0].signal.aborted).toBe(true)
    await first
    const next = core.invoke('ai:stream', request, context)
    expect(pending).toHaveLength(2)
    pending[1].finish()
    await next
  })

  it('aborts on disconnect and releases the request ID for a later connection', async () => {
    const disconnect = new AbortController()
    const context: ApiContext = { transport: 'web', senderId: 9, signal: disconnect.signal }
    const first = core.invoke('ai:stream', request, context)
    disconnect.abort()
    expect(pending[0].signal.aborted).toBe(true)
    await first
    const next = core.invoke('ai:stream', request, { transport: 'web', senderId: 9 })
    expect(pending).toHaveLength(2)
    pending[1].finish()
    await next
  })

  it('requires caller identity for remote streams while preserving direct calls', async () => {
    const chunks: unknown[] = []
    await core.invoke('ai:stream', request, {
      transport: 'http',
      emit: (_channel, chunk) => chunks.push(chunk),
    })
    expect(pending).toHaveLength(0)
    expect(chunks).toContainEqual({
      requestId: request.requestId,
      type: 'error',
      error: 'AI streaming requires a caller session.',
    })
    const direct = core.invoke('ai:stream', request)
    expect(pending).toHaveLength(1)
    pending[0].finish()
    await direct
  })
})
