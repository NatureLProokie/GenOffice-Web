import { EventEmitter } from 'node:events'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { streamForProvider } from '@genoffice/ai-provider'
import { AI_PROVIDER_CHANNELS } from '@genoffice/backend-core/ai-provider-service'
import { attachElectronAiProvider } from '../src/ai-provider'
import type { ElectronIpcEventLike } from '../src/index'

vi.mock('@genoffice/ai-provider', async (original) => ({
  ...(await original<typeof import('@genoffice/ai-provider')>()),
  streamForProvider: vi.fn(),
}))
vi.mock('@genoffice/ai-provider/trace', () => ({ startAiTrace: () => undefined }))

let dir: string
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'electron-ai-'))
})
afterEach(() => {
  rmSync(dir, { recursive: true, force: true })
  vi.clearAllMocks()
})

function fakeIpc() {
  const handlers = new Map<string, (event: ElectronIpcEventLike, ...args: unknown[]) => unknown>()
  return {
    handlers,
    ipcMain: {
      handle: (
        channel: string,
        listener: (event: ElectronIpcEventLike, ...args: unknown[]) => unknown,
      ) => {
        if (handlers.has(channel)) throw new Error('duplicate registration: ' + channel)
        handlers.set(channel, listener)
      },
      removeHandler: (channel: string) => {
        handlers.delete(channel)
      },
    },
  }
}

describe('standalone editor shared AI adapter', () => {
  it('persists settings and broadcasts through the host, leaving shell channels untouched', async () => {
    const { ipcMain, handlers } = fakeIpc()
    const shellHandler = vi.fn()
    ipcMain.handle('ai:chat', shellHandler)
    const broadcast = vi.fn()
    const settingsPath = join(dir, 'ai-settings.json')
    const attached = attachElectronAiProvider({
      ipcMain,
      settingsPath,
      ownedChannels: new Set(['ai:chat']),
      context: { broadcast },
    })
    expect(new Set(handlers.keys())).toEqual(new Set(AI_PROVIDER_CHANNELS))
    expect(attached.channels).not.toContain('ai:chat')
    const event = { sender: { id: 4 } }
    const settings = (await handlers.get('ai:get-settings')!(event)) as Record<string, unknown>
    await handlers.get('ai:set-settings')!(event, settings)
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toMatchObject({
      provider: settings.provider,
      providers: { genspark: { apiKey: '' } },
    })
    expect(broadcast).toHaveBeenCalledWith('ai:settings-changed', undefined)
    attached.detach()
    expect([...handlers.keys()]).toEqual(['ai:chat'])
    expect(handlers.get('ai:chat')).toBe(shellHandler)
  })

  it('does not initialize a second service when the shell owns all provider channels', () => {
    const { ipcMain, handlers } = fakeIpc()
    const onShutdown = vi.fn()
    const attached = attachElectronAiProvider({
      ipcMain,
      settingsPath: join(dir, 'unused.json'),
      ownedChannels: new Set(AI_PROVIDER_CHANNELS),
      onShutdown,
    })
    expect(attached.channels).toEqual([])
    expect(handlers.size).toBe(0)
    expect(onShutdown).not.toHaveBeenCalled()
    attached.detach()
  })

  it('isolates cancellation by renderer and aborts on WebContents destruction', async () => {
    const streams: Array<{ signal: AbortSignal }> = []
    vi.mocked(streamForProvider).mockImplementation(
      async (_provider, _config, _system, _messages, _tools, _tokens, callbacks) =>
        new Promise<void>((_resolve, reject) => {
          const signal = callbacks.signal!
          streams.push({ signal })
          signal.addEventListener('abort', () => reject(new Error('aborted')), { once: true })
        }),
    )
    const { ipcMain, handlers } = fakeIpc()
    attachElectronAiProvider({ ipcMain, settingsPath: join(dir, 'unused.json') })
    function renderer(id: number) {
      return Object.assign(new EventEmitter(), {
        id,
        send: vi.fn(),
        isDestroyed: () => false,
        getURL: () => 'app://docs/',
      })
    }
    const first = renderer(1)
    const second = renderer(2)
    const request = {
      requestId: 'same',
      settings: {
        provider: 'openai',
        providers: { openai: { apiKey: 'test', model: 'test' } },
      },
      system: '',
      messages: [],
    }
    const firstCall = handlers.get('ai:stream')!({ sender: first }, request)
    const secondCall = handlers.get('ai:stream')!({ sender: second }, request)
    expect(streams).toHaveLength(2)
    await handlers.get('ai:stream-cancel')!({ sender: second }, 'same')
    expect(streams[0].signal.aborted).toBe(false)
    expect(streams[1].signal.aborted).toBe(true)
    first.emit('destroyed')
    expect(streams[0].signal.aborted).toBe(true)
    await Promise.all([firstCall, secondCall])
    expect(second.send).toHaveBeenCalledWith('ai:stream-chunk', { requestId: 'same', type: 'done' })
  })
})
