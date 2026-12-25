import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import type { ApiContext, ApiFileDialogOptions } from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { rendererStateKey } from './renderer-state-key'
import {
  agentTarget,
  bundledSkillFrom,
  buildSkillZip,
  currentSkillInstalled,
  detectAgents,
  findLegacySkillCopies,
  installSkill,
  LEDGER_KEY,
  ledgerFromSettings,
  readInstallState,
  sweepLegacySkillCopies,
  uninstallSkill,
  type BundledSkill,
  type SkillLedger,
} from '@genoffice/cli/agent-skills'
import { inspectCliLink } from '@genoffice/cli/install'
import { readAppSettings, writeAppSetting } from './settings'
import {
  importSkillDir,
  importSkillMd,
  importSkillZip,
  installRecommendedSkill,
  isKnownSkillPath,
  readSkillBody,
  removeSkill,
  recommendedSkills,
  skillsRoot,
  usableSkills,
} from './imported-skills'
import { isInstallableSkillDir } from './skill-target'
import {
  INTEGRATIONS_CHANNELS,
  type AgentId,
  type IntegrationsStatus,
  type LegacySweepResult,
  type SkillInstallState,
} from '@genoffice/api-contract/integrations'
import type { FoundSkill, RecommendedSkill } from './found-skill'

export interface IntegrationsServiceOptions {
  settingsPath: string
  userDataDir: string
  downloadsDir: string
  cliDir: string
  skillPath: string
  cliPackageJson: string
  recommendedSkillsDir: string
  ephemeral?: boolean
  copyText?: (text: string, context: ApiContext) => void | Promise<void>
}

/** Settings → Integrations: probe, install, uninstall, zip. No write happens without a click in that pane. */
export function registerIntegrationsService(core: BackendCore, deps: IntegrationsServiceOptions): void {
  const bundled = (): BundledSkill => bundledSkillFrom(readFileSync(deps.skillPath))
  const ledger = (): SkillLedger => ledgerFromSettings(readAppSettings(deps.settingsPath))
  const saveLedger = (l: SkillLedger) => writeAppSetting(deps.settingsPath, LEDGER_KEY, l)
  // the only non-agent directory installSkill may write to is the one the user just picked
  const pickedSkillDirs = new Map<string, { path: string | null }>()
  function pickedDirectory(context: ApiContext): { path: string | null } {
    if (context.signal?.aborted) throw new Error('The client session closed')
    const key = rendererStateKey(context)
    if (!key) throw new Error('A client session is required')
    let picked = pickedSkillDirs.get(key)
    if (!picked) {
      picked = { path: null }
      pickedSkillDirs.set(key, picked)
      context.signal?.addEventListener('abort', () => pickedSkillDirs.delete(key), { once: true })
    }
    return picked
  }
  const vouchedSkillDirs = (context: ApiContext): string[] => {
    const picked = pickedDirectory(context).path
    return [...detectAgents().map((agent) => agent.skillsDir), ...(picked ? [picked] : [])]
  }
  const stateOf = (skillsDir: string): SkillInstallState =>
    readInstallState(skillsDir, bundled(), ledger())

  core.register(INTEGRATIONS_CHANNELS.status, (): IntegrationsStatus => {
    const skill = bundled()
    const l = ledger()
    const launcher = join(deps.cliDir, process.platform === 'win32' ? 'genoffice.cmd' : 'genoffice')
    return {
      cli: {
        ...inspectCliLink({ launcher }),
        launcherDir: deps.cliDir,
        ephemeral: deps.ephemeral === true,
        version: cliVersion(deps.cliPackageJson),
      },
      skillVersion: skill.version,
      skillNeedsCli: /^\s+cli:\s*['"]?>=\s*(\d+\.\d+\.\d+)/m.exec(skill.text)?.[1] ?? '',
      agents: detectAgents().map((a) => ({ ...a, state: readInstallState(a.skillsDir, skill, l) })),
      legacy: findLegacySkillCopies(l),
    }
  })

  core.register(
    INTEGRATIONS_CHANNELS.installSkill,
    (target: { agentId?: AgentId; dir?: string }, context: ApiContext): SkillInstallState => {
      if (!target || typeof target !== 'object') throw new Error('unknown skill target')
      const skillsDir = target.dir ?? agentTarget(target.agentId!)?.skillsDir
      if (!skillsDir) throw new Error('unknown skill target')
      if (target.dir && !isInstallableSkillDir(skillsDir, vouchedSkillDirs(context))) {
        throw new Error('unknown skill target')
      }
      const l = ledger()
      installSkill(skillsDir, bundled(), l)
      // the shared `.agents` row replaced the per-tool copies; once it holds our
      // skill the old ones are stale duplicates, so they go with it
      if (currentSkillInstalled(l)) sweepLegacySkillCopies(l)
      saveLedger(l)
      return stateOf(skillsDir)
    },
  )

  core.register(INTEGRATIONS_CHANNELS.sweepLegacySkillCopies, (): LegacySweepResult => {
    const l = ledger()
    // without the current copy the legacy ones are all the user has
    if (!currentSkillInstalled(l)) {
      throw new Error('the shared .agents copy is not installed yet')
    }
    const sweep = sweepLegacySkillCopies(l)
    if (sweep.removed.length) saveLedger(l)
    return sweep
  })

  core.register(
    INTEGRATIONS_CHANNELS.uninstallSkill,
    (agentId: AgentId): SkillInstallState => {
      const target = agentTarget(agentId)
      if (!target) throw new Error('unknown skill target')
      const l = ledger()
      if (uninstallSkill(target.skillsDir, l)) saveLedger(l)
      return stateOf(target.skillsDir)
    },
  )

  // dialog titles come from the renderer, which owns the UI language
  core.register(
    INTEGRATIONS_CHANNELS.pickSkillDir,
    async (title: string, context: ApiContext): Promise<string | null> => {
      const picked = await pick(context, {
        title: String(title ?? ''),
        properties: ['openDirectory', 'createDirectory'],
      })
      pickedDirectory(context).path = picked
      return picked
    },
  )

  core.register(
    INTEGRATIONS_CHANNELS.saveSkillZip,
    async (title: string, context: ApiContext): Promise<string | null> => {
      const skill = bundled()
      const opts: ApiFileDialogOptions = {
        title: String(title ?? ''),
        defaultPath: join(deps.downloadsDir, `genoffice-skill-${skill.version}.zip`),
        filters: [{ name: 'ZIP', extensions: ['zip'] }],
      }
      const r = await context.dialog?.showSaveDialog(opts)
      if (!r || r.canceled || !r.filePath) return null
      writeFileSync(r.filePath, await buildSkillZip(skill))
      return r.filePath
    },
  )

  core.register(INTEGRATIONS_CHANNELS.copyText, async (text: string, context: ApiContext): Promise<void> => {
    if (typeof text === 'string') {
      if (!deps.copyText) throw new Error('Clipboard access is unavailable')
      await deps.copyText(text, context)
    }
  })

  core.register(INTEGRATIONS_CHANNELS.listSkills, async (): Promise<FoundSkill[]> =>
    usableSkills(deps.userDataDir),
  )

  core.register(INTEGRATIONS_CHANNELS.removeSkill, (name: string): void => {
    removeSkill(name, deps.userDataDir)
  })

  core.register(
    INTEGRATIONS_CHANNELS.listRecommendedSkills,
    async (): Promise<RecommendedSkill[]> =>
      recommendedSkills(deps.recommendedSkillsDir, deps.userDataDir),
  )

  core.register(INTEGRATIONS_CHANNELS.installRecommendedSkill, (name: unknown): FoundSkill => {
    if (typeof name !== 'string') throw new Error('unknown skill')
    return installRecommendedSkill(name, deps.recommendedSkillsDir, deps.userDataDir)
  })

  core.register(INTEGRATIONS_CHANNELS.skillBody, (path: string): string => {
    // the path came from the renderer, so it is only a file we just listed
    const roots = [skillsRoot(deps.userDataDir), deps.recommendedSkillsDir]
    if (!roots.some((root) => isKnownSkillPath(path, root))) {
      throw new Error('unknown skill')
    }
    return readSkillBody(path)
  })

  // the only writes: a person pressed Import and picked something in a dialog
  // this process owns, so the source path never comes from the renderer
  const pick = async (context: ApiContext, opts: ApiFileDialogOptions): Promise<string | null> => {
    const result = await context.dialog?.showOpenDialog(opts)
    return !result || result.canceled ? null : (result.filePaths[0] ?? null)
  }

  core.register(
    INTEGRATIONS_CHANNELS.importSkillFolder,
    async (title: string, context: ApiContext): Promise<FoundSkill | null> => {
      const dir = await pick(context, { title: String(title ?? ''), properties: ['openDirectory'] })
      return dir ? importSkillDir(dir, deps.userDataDir) : null
    },
  )

  core.register(
    INTEGRATIONS_CHANNELS.importSkillZip,
    async (title: string, context: ApiContext): Promise<FoundSkill | null> => {
      const file = await pick(context, {
        title: String(title ?? ''),
        properties: ['openFile'],
        filters: [{ name: 'Skill package', extensions: ['zip', 'md'] }],
      })
      if (!file) return null
      return /\.md$/i.test(file)
        ? importSkillMd(file, deps.userDataDir)
        : importSkillZip(file, deps.userDataDir)
    },
  )
}

function cliVersion(packageJson: string): string {
  try {
    return String(JSON.parse(readFileSync(packageJson, 'utf-8')).version ?? '')
  } catch {
    return ''
  }
}
