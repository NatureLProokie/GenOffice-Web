import { attachElectronAiProvider } from '@genoffice/backend-adapter-electron/ai-provider'
import { attachElectronBackend, type ElectronIpcEventLike } from '@genoffice/backend-adapter-electron'
import { BackendCore } from '@genoffice/backend-core/core'
import { createPreferencesService, registerPreferences } from '@genoffice/backend-core/preferences'
import { app, ipcMain, shell, webContents } from 'electron'
import { join } from 'node:path'
import { AI_CHANNELS as ai } from '../shared/api'

/** Whiteboard launched outside Shell still uses the shared, persisted panel settings. */
export function registerStandaloneAi(): void {
  const openLogin = (url: string) => void shell.openExternal(url)
  const contextForEvent = ({sender,senderFrame}: ElectronIpcEventLike) => {
    if (!sender || senderFrame !== sender.mainFrame) throw new Error('Invalid whiteboard AI frame.')
    return {}
  }
  const broadcast = (channel:string,payload:unknown) => {
    for (const contents of webContents.getAllWebContents()) {
      if (!contents.isDestroyed()) contents.send(channel, payload)
    }
  }
  attachElectronAiProvider({
    ipcMain,
    settingsPath: join(app.getPath('userData'), 'ai-settings.json'),
    openExternal: openLogin,
    onShutdown: (shutdown) => app.once('before-quit', shutdown),
    contextForEvent,
    context: {broadcast},
  })
  const core=new BackendCore()
  registerPreferences(core,createPreferencesService({
    settingsPath: join(app.getPath('userData'),'settings.json'),
    hooks:{onAiPanelPrefsChanged:prefs=>broadcast(ai.panelPrefsChanged,prefs)},
  }))
  attachElectronBackend({core,ipcMain,contextForEvent,includeMethods:[ai.panelPrefs,ai.setPanelPrefs]})
}
