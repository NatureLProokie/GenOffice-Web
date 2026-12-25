import { app, ipcMain } from 'electron'
import { join } from 'node:path'
import { BackendCore } from '@genoffice/backend-core/core'
import { registerUserSkillsService } from '@genoffice/backend-core/user-skills-service'
import { createCliRunner, type CliRunner } from '@genoffice/backend-core/mcp/cli-runner'
import { attachElectronBackend } from '@genoffice/backend-adapter-electron'

export { allowedRootsFor, cliCwdFor, validateCliArgs } from '@genoffice/backend-core/user-skills-service'
export type { UserSkillEntry } from '@genoffice/api-contract'

export interface UserSkillsDeps {
  cliRunner: () => CliRunner
  folderRoots: () => readonly string[]
  senderFile: (webContentsId: number) => string | undefined
}

export function registerUserSkillsIpc(deps: UserSkillsDeps): void {
  const core = new BackendCore()
  registerUserSkillsService(core, {
    ...deps,
    userDataDir: app.getPath('userData'),
    senderFile: (context) => typeof context.senderId === 'number'
      ? deps.senderFile(context.senderId)
      : undefined,
  })
  attachElectronBackend({ core, ipcMain })
}

/** The CLI entry bundled with the desktop application. */
export function bundledCliEntry(): string {
  return app.isPackaged
    ? join(process.resourcesPath, 'cli', 'genoffice.cjs')
    : join(app.getAppPath(), '..', 'packages', 'cli', 'dist', 'genoffice.cjs')
}

export function makeUserCliRunner(): CliRunner {
  return createCliRunner({ executable: process.execPath, entry: bundledCliEntry() })
}
