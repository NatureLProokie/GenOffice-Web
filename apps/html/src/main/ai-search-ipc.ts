import { attachElectronAiProvider } from '@genoffice/backend-adapter-electron/ai-provider'
import { app, ipcMain, shell, webContents } from 'electron'
import { join } from 'node:path'

let searchIpcRegistered = false

/** Standalone HTML binds the same provider/search service as the shell and Web host. */
export function registerHtmlAiSearchIpc(): void {
  if (searchIpcRegistered) return
  searchIpcRegistered = true
  attachElectronAiProvider({
    ipcMain,
    settingsPath: join(app.getPath('userData'), 'ai-settings.json'),
    openExternal: (url) => void shell.openExternal(url),
    onShutdown: (shutdown) => app.once('before-quit', shutdown),
    context: {
      broadcast: (channel, payload) => {
        for (const contents of webContents.getAllWebContents())
          if (!contents.isDestroyed()) contents.send(channel, payload)
      },
    },
  })
}
