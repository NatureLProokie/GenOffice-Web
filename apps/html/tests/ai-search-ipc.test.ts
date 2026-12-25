import { beforeEach, describe, expect, it, vi } from 'vitest'

const attach = vi.fn()

vi.mock('electron', () => ({
  app: { getPath: vi.fn(() => '/UserData'), once: vi.fn() },
  ipcMain: {},
  shell: { openExternal: vi.fn() },
  webContents: { getAllWebContents: vi.fn(() => []) },
}))

vi.mock('@genoffice/backend-adapter-electron/ai-provider', () => ({
  attachElectronAiProvider: (...args: unknown[]) => attach(...(args as [])),
}))

let registerHtmlAiSearchIpc: typeof import('../src/main/ai-search-ipc').registerHtmlAiSearchIpc

beforeEach(async () => {
  vi.resetModules()
  attach.mockReset()
  ;({ registerHtmlAiSearchIpc } = await import('../src/main/ai-search-ipc'))
})

describe('registerHtmlAiSearchIpc', () => {
  it('attaches the shared AI provider service once with the standalone settings path', () => {
    registerHtmlAiSearchIpc()
    expect(attach).toHaveBeenCalledTimes(1)
    expect(attach.mock.calls[0]?.[0]).toMatchObject({
      settingsPath: expect.stringContaining('ai-settings.json'),
    })
    registerHtmlAiSearchIpc()
    expect(attach).toHaveBeenCalledTimes(1)
  })
})
