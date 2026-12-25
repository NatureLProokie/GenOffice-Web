import { expect, it } from 'vitest'
import { BackendCore } from '@genoffice/backend-core/core'
import { registerZoteroCommandService } from '@genoffice/backend-core/zotero-command-service'
import { attachElectronBackend, type ElectronIpcEventLike } from '../src/index'

it('routes Zotero requests and renderer responses through the Electron adapter', async () => {
  const core = new BackendCore()
  let result: unknown
  registerZoteroCommandService(core, {
    createClient: () => ({
      run: async (_command, handle) => {
        result = await handle({ command: 'Document_getFields', args: [] })
      },
      close: () => {},
    }),
  })
  const handlers = new Map<string, (event: ElectronIpcEventLike, ...args: unknown[]) => unknown>()
  const attachment = attachElectronBackend({
    core,
    ipcMain: {
      handle: (name, handler) => {
        handlers.set(name, handler)
      },
      removeHandler: (name) => {
        handlers.delete(name)
      },
    },
    includeMethods: ['zotero:command', 'zotero:respond'],
  })
  const sender = {
    id: 17,
    isDestroyed: () => false,
    send: (name: string, request: unknown) => {
      expect(name).toBe('zotero:request')
      const requestId = (request as { requestId: string }).requestId
      void handlers.get('zotero:respond')!(
        { sender },
        { requestId, ok: true, result: ['desktop-field'] },
      )
    },
  }
  try {
    expect(attachment.channels.sort()).toEqual(['zotero:command', 'zotero:respond'])
    await expect(handlers.get('zotero:command')!({ sender }, 'refresh')).resolves.toEqual({
      ok: true,
    })
    expect(result).toEqual(['desktop-field'])
  } finally {
    attachment.detach()
  }
  expect(handlers.size).toBe(0)
})
