import { app, ipcMain, net, shell, webContents } from 'electron'
import { join } from 'node:path'
import { setAiUserAgent, setRescueFetch } from '@genoffice/ai-provider'
import { attachElectronAiProvider } from '@genoffice/backend-adapter-electron/ai-provider'
import { tm } from './i18n-main'

export function slidesAiTemplateMessages() {
  return {
    templateNameInvalid: tm('errTplNameInvalid'),
    templateMissing: (name: string) => tm('errTplMissing', { name }),
    templateNoSkill: (name: string) => tm('errTplNoSkill', { name }),
  }
}

/** Standalone provider. Shell windows already use the shared provider instance. */
export function registerAiIpc(): void {
  setRescueFetch((url, init) => net.fetch(url, init))
  setAiUserAgent(`GenOffice/${app.getVersion()}`)
  attachElectronAiProvider({
    ipcMain,
    settingsPath: join(app.getPath('userData'), 'ai-settings.json'),
    messages: {
      gskNotLoggedIn: () => tm('errGskNotLoggedIn'),
      noApiKey: (provider) => tm('errNoApiKey', { provider }),
      noModel: () => tm('errNoModel'),
    },
    openExternal: (url) => void shell.openExternal(url),
    onShutdown: (shutdown) => app.once('before-quit', shutdown),
    context: {
      broadcast: (channel, payload) => {
        for (const wc of webContents.getAllWebContents())
          if (!wc.isDestroyed()) wc.send(channel, payload)
      },
    },
  })
}
