import { describe, expect, it } from 'vitest'
import { ApiError, type ApiContext } from '@genoffice/api-contract'
import { attachElectronBackend, type ElectronIpcEventLike } from '../src/index'

function fakeIpcMain() {
  const handlers = new Map<
    string,
    (event: ElectronIpcEventLike, ...args: unknown[]) => unknown
  >()
  return {
    handlers,
    ipcMain: {
      handle(
        channel: string,
        listener: (event: ElectronIpcEventLike, ...args: unknown[]) => unknown,
      ) {
        handlers.set(channel, listener)
      },
      removeHandler(channel: string) {
        handlers.delete(channel)
      },
    },
  }
}

describe('Electron adapter', () => {
  it('exposes every core method as an ipcMain channel and passes transport context', async () => {
    const seen: Array<{ method: string; params: unknown; ctx?: ApiContext }> = []
    const core = {
      has: () => true,
      methods: () => ['test:echo', 'test:multi'],
      invoke: async (method: string, params?: unknown, ctx?: ApiContext) => {
        seen.push({ method, params, ctx })
        return { method, params }
      },
    }
    const { handlers, ipcMain } = fakeIpcMain()
    const attached = attachElectronBackend({ core, ipcMain })
    expect(attached.channels).toEqual(['test:echo', 'test:multi'])
    expect([...handlers.keys()]).toEqual(['test:echo', 'test:multi'])

    const echo = handlers.get('test:echo')!
    await expect(echo({ sender: { id: 7 } }, { a: 1 })).resolves.toEqual({
      method: 'test:echo',
      params: { a: 1 },
    })
    expect(seen[0].ctx).toMatchObject({ transport: 'electron', senderId: 7 })
    expect(seen[0].ctx?.signal).toBeInstanceOf(AbortSignal)

    const multi = handlers.get('test:multi')!
    await multi({ sender: { id: 9 } }, 'a', 'b')
    expect(seen[1].params).toEqual(['a', 'b'])

    attached.detach()
    expect(handlers.size).toBe(0)
  })

  it('lets core errors propagate to ipcRenderer.invoke', async () => {
    const core = {
      has: () => true,
      methods: () => ['test:fail'],
      invoke: async () => {
        throw new ApiError('permission-denied', 'nope')
      },
    }
    const { handlers, ipcMain } = fakeIpcMain()
    attachElectronBackend({ core, ipcMain })
    await expect(handlers.get('test:fail')!({ sender: { id: 1 } })).rejects.toMatchObject({
      code: 'permission-denied',
      message: 'nope',
    })
  })

  it('can leave Electron-specific methods with their existing IPC handlers', () => {
    const core = {
      has: () => true,
      methods: () => ['shared:method', 'desktop:method'],
      invoke: async (method: string) => method,
    }
    const { handlers, ipcMain } = fakeIpcMain()
    const attached = attachElectronBackend({
      core,
      ipcMain,
      includeMethods: ['shared:method'],
    })

    expect(attached.channels).toEqual(['shared:method'])
    expect([...handlers.keys()]).toEqual(['shared:method'])
    attached.detach()
    expect(handlers.size).toBe(0)
  })

  it('merges context derived from the invoking renderer with shared adapter context', async () => {
    let received: ApiContext | undefined
    const core = {
      has: () => true,
      methods: () => ['test:context'],
      invoke: async (_method: string, _params?: unknown, ctx?: ApiContext) => {
        received = ctx
      },
    }
    const { handlers, ipcMain } = fakeIpcMain()
    attachElectronBackend({
      core,
      ipcMain,
      context: { broadcast: () => undefined },
      contextForEvent: (event) => ({ meta: { url: event.sender?.getURL?.() } }),
    })

    await handlers.get('test:context')!({
      sender: { id: 42, getURL: () => 'file:///docs/index.html' },
    })
    expect(received).toMatchObject({
      transport: 'electron',
      senderId: 42,
      meta: { url: 'file:///docs/index.html' },
    })
    expect(received?.broadcast).toBeTypeOf('function')
  })

  it('keeps a renderer signal alive across invokes and aborts it when the renderer is destroyed', async () => {
    const signals: AbortSignal[] = []
    const core = {
      has: () => true,
      methods: () => ['test:lifecycle'],
      invoke: async (_method: string, _params?: unknown, ctx?: ApiContext) => {
        if (ctx?.signal) signals.push(ctx.signal)
      },
    }
    const { handlers, ipcMain } = fakeIpcMain()
    attachElectronBackend({ core, ipcMain })
    let destroyed = false
    let onDestroyed: (() => void) | undefined
    const sender = {
      id: 77,
      isDestroyed: () => destroyed,
      once: (_event: 'destroyed', listener: () => void) => {
        onDestroyed = listener
      },
    }
    const invoke = handlers.get('test:lifecycle')!

    await invoke({ sender })
    await invoke({ sender })
    expect(signals).toHaveLength(2)
    expect(signals[0]).toBe(signals[1])
    expect(signals[0].aborted).toBe(false)

    destroyed = true
    onDestroyed?.()
    expect(signals[0].aborted).toBe(true)
  })
})
