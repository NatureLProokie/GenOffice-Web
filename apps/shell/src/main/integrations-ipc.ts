import { app, clipboard, dialog, ipcMain, type BrowserWindow, type OpenDialogOptions, type SaveDialogOptions } from 'electron'
import { BackendCore } from '@genoffice/backend-core/core'
import { registerIntegrationsService } from '@genoffice/backend-core/integrations-service'
import { attachElectronBackend } from '@genoffice/backend-adapter-electron'
import { isEphemeralInstall } from './cli-link'

export interface IntegrationsDeps {
  settingsPath: () => string
  window: () => BrowserWindow | null
  cliDir: string
  skillPath: string
  cliPackageJson: string
  recommendedSkillsDir: string
}

export function registerIntegrationsIpc(deps: IntegrationsDeps): void {
  const core = new BackendCore()
  registerIntegrationsService(core, {
    ...deps,
    settingsPath: deps.settingsPath(),
    userDataDir: app.getPath('userData'),
    downloadsDir: app.getPath('downloads'),
    ephemeral: app.isPackaged && isEphemeralInstall(process.resourcesPath, process.env),
    copyText: (text) => clipboard.writeText(text),
  })
  attachElectronBackend({
    core,
    ipcMain,
    contextForEvent: () => {
      const parent = deps.window()
      return {
        dialog: {
          showOpenDialog: (options) => parent
            ? dialog.showOpenDialog(parent, (options ?? {}) as OpenDialogOptions)
            : dialog.showOpenDialog((options ?? {}) as OpenDialogOptions),
          showSaveDialog: (options) => parent
            ? dialog.showSaveDialog(parent, (options ?? {}) as SaveDialogOptions)
            : dialog.showSaveDialog((options ?? {}) as SaveDialogOptions),
          showMessageBox: (options) => parent
            ? dialog.showMessageBox(parent, options)
            : dialog.showMessageBox(options),
        },
      }
    },
  })
}
