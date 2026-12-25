import { readFileSync } from 'node:fs'
import type { AgentMessage } from '@genoffice/agent-core'
import { streamForProvider } from '@genoffice/ai-provider'
import { gskApiKey } from '@genoffice/ai-search'
import type { BackendCore } from './core'
import {
  buildNamingInstruction,
  excerptForNaming,
  NAMING_MAX_TOKENS,
  sanitizeFileStem,
} from './ai-naming'
import { resolveNamingProvider, type WorkspaceModel } from './ai-naming-provider'

export const AI_NAMING_SUGGEST_CHANNEL = 'ai:suggest-file-name'

export interface AiNamingDeps {
  /** userData/ai-settings.json */
  aiSettingsPath: string
  workspaceModel?: WorkspaceModel
  lang: () => string
  /** test seam; defaults to the shared ai-search key lookup */
  apiKey?: () => string
  warn?: (message: string, error: unknown) => void
}

function readAiSettingsFile(path: string): unknown {
  try {
    return JSON.parse(readFileSync(path, 'utf8')) as unknown
  } catch {
    // no file yet, or unreadable: a naming attempt will simply be declined
    return {}
  }
}

async function askModel(deps: AiNamingDeps, content: string, lang: string): Promise<string> {
  const target = resolveNamingProvider(
    readAiSettingsFile(deps.aiSettingsPath),
    deps.apiKey ? deps.apiKey() : gskApiKey(),
    deps.workspaceModel,
  )
  if (!target) return ''

  let out = ''
  const messages: AgentMessage[] = [
    { role: 'user', text: buildNamingInstruction(excerptForNaming(content), lang) },
  ]
  const controller = new AbortController()
  const timer = setTimeout(() => controller.abort(), 30_000)
  try {
    await streamForProvider(target.provider, target.config, '', messages, [], NAMING_MAX_TOKENS, {
      onDelta: (text) => {
        out += text
      },
      onToolCall: () => {},
      signal: controller.signal,
    })
  } catch (err) {
    deps.warn?.('[shell] file naming failed:', err)
    return ''
  } finally {
    clearTimeout(timer)
  }
  return sanitizeFileStem(out.split('\n').find((line) => line.trim()) ?? '')
}

export function registerAiNamingService(core: BackendCore, deps: AiNamingDeps): void {
  core.register(
    AI_NAMING_SUGGEST_CHANNEL,
    async (input): Promise<{ ok: boolean; name?: string; reason?: string }> => {
      const content =
        typeof (input as { content?: unknown } | undefined)?.content === 'string'
          ? (input as { content: string }).content
          : ''
      if (!content.trim()) return { ok: false, reason: 'empty-content' }
      const name = await askModel(deps, content, deps.lang())
      if (!name) return { ok: false, reason: 'empty-name' }
      return { ok: true, name }
    },
  )
}
