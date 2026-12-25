import { readFileSync } from 'node:fs'
import { WORKSPACE_MODEL_ID as sharedId } from '@genoffice/api-contract'
import { WORKSPACE_AI_BASE, type WorkspaceModel } from './ai-naming-provider'
import { restrictFileToOwner, writeJsonAtomic } from '@genoffice/electron-utils/atomic-write'
import {
  AiCreditsError,
  AiTimeoutError,
  activeProvider,
  chatForProvider,
  defaultAiSettings,
  isAiNetworkError,
  isAiOverloadedError,
  isAiRegionBlockedError,
  maxOutputTokensOf,
  removeCustomEndpoint,
  resolveCustomEndpoints,
  resolveAiSettings,
  resolveProfileCredential,
  sanitizeAiSettings,
  sanitizeCliPath,
  streamForProvider,
  testMediaProvider,
  type AiChatRequest,
  type AiMediaProviderConfig,
  type AiMediaProviderId,
  type AiSearchProviderId,
  type AiSettings,
  type AiStreamChunk,
  type AiStreamRequest,
  type LegacyAiSettings,
} from '@genoffice/ai-provider'
import { listCodexModels, shutdownCodexAppServers } from '@genoffice/ai-provider/codex-app-server'
import { startAiTrace } from '@genoffice/ai-provider/trace'
import { listCustomModelsForIpc } from '@genoffice/ai-provider/custom-models'
import {
  ensureGenofficeLogin,
  gskApiKey,
  gskLoginInfo,
  hasGskAuth,
  imageSearchTool,
  noteGskCallFailure,
  setGenofficeLoginOpener,
  testSearchProvider,
  webSearchTool,
} from '@genoffice/ai-search'
import type { BackendCore } from './core'
import { rendererStateKey } from './renderer-state-key'
import type { ApiContext } from '@genoffice/api-contract'

export interface AiProviderMessages {
  gskNotLoggedIn(): string
  noApiKey(provider: string): string
  noModel(): string
  busy(): string
  region(): string
}

export interface AiProviderServiceOptions {
  settingsPath: string
  workspaceModel?: WorkspaceModel
  openExternal?: (url: string) => void
  messages?: Partial<AiProviderMessages>
  onShutdown?: (shutdown: () => void) => void
}

/** Kept together when a standalone editor falls back to its own shared service. */
export const AI_PROVIDER_CHANNELS = [
  'ai:get-settings',
  'ai:gsk-status',
  'ai:gsk-login',
  'ai:set-settings',
  'ai:codex-models',
  'ai:custom-models',
  'ai:stream',
  'ai:stream-cancel',
  'ai:web-search',
  'ai:image-search',
  'ai:search-test',
  'ai:media-test',
  'ai:chat',
] as const

const DEFAULT_MESSAGES: AiProviderMessages = {
  gskNotLoggedIn: () => 'Sign in to GenOffice to use this provider.',
  noApiKey: (provider) => `No API key is configured for ${provider}.`,
  noModel: () => 'Select a model for this provider.',
  busy: () => 'The AI service is busy. Try again shortly.',
  region: () => 'This AI service is unavailable in your region.',
}

function readSettings(path: string): Partial<AiSettings> & LegacyAiSettings {
  try {
    return JSON.parse(readFileSync(path, 'utf8')) as Partial<AiSettings> & LegacyAiSettings
  } catch {
    return {}
  }
}

function requestArgs(params: unknown): unknown[] {
  return Array.isArray(params) ? params : [params]
}

function streamKey(ctx: ApiContext, requestId: string): string | null {
  const caller = rendererStateKey(ctx) ?? (ctx.transport === 'direct' ? 'direct' : null)
  return caller === null ? null : JSON.stringify([caller, requestId])
}

export function registerAiProviderService(
  core: BackendCore,
  options: AiProviderServiceOptions,
): void {
  const messages: AiProviderMessages = { ...DEFAULT_MESSAGES, ...options.messages }
  const activeStreams = new Map<string, AbortController>()
  // The virtual endpoint is safe to send to renderers. Only resolve the private
  // route after validating the request, and replace its entire profile together.
  const sharedUrl = WORKSPACE_AI_BASE
  function requestSettings(input: unknown) {
    const settings = sanitizeAiSettings(input)
    if (settings?.provider === 'custom' && settings.providers.custom?.baseUrl === sharedUrl) {
      const target = options.workspaceModel?.()
      if (!target) return null
      settings.providers.custom = target
    }
    return settings
  }
  setGenofficeLoginOpener(options.openExternal ?? null)
  options.onShutdown?.(shutdownCodexAppServers)

  core.register('ai:get-settings', (): AiSettings => {
    const stored = readSettings(options.settingsPath)
    if ((stored.provider ?? 'genspark') === 'genspark' && stored.gskToolsEnabled === false) {
      stored.gskToolsEnabled = true
      writeJsonAtomic(options.settingsPath, stored, 0o600)
    }
    restrictFileToOwner(options.settingsPath)
    let settings = resolveAiSettings(stored, defaultAiSettings())
    settings.provider = activeProvider(settings)
    if (options.workspaceModel) {
      const shared = options.workspaceModel()
      const selected = settings.customEndpoint === sharedId
      if (settings.customEndpoints?.some((entry) => entry.id === sharedId)) {
        settings = removeCustomEndpoint(settings, sharedId)
      }
      if (shared) {
        const useShared =
          (settings.provider === 'custom' && selected) ||
          (settings.provider === 'genspark' && !hasGskAuth())
        return resolveCustomEndpoints({
          ...settings,
          ...(useShared
            ? { provider: 'custom', customEndpoint: sharedId, gskToolsEnabled: false }
            : {}),
          customEndpoints: [
            ...(settings.customEndpoints ?? []),
            {
              id: sharedId,
              name: '工作区共享模型',
              model: shared.model,
              models: [shared.model],
              baseUrl: sharedUrl,
              apiKey: 'managed-by-workspace',
            },
          ],
        })
      }
      // Removing the selected endpoint also moves the custom slot to the
      // first personal profile. Never silently bill it for a workspace request.
      settings.provider =
        selected && settings.provider === 'custom' ? 'genspark' : activeProvider(settings)
    }
    return settings
  })

  core.register('ai:gsk-status', async (withEmail) => {
    if (!hasGskAuth()) return { loggedIn: false }
    if (withEmail !== true) return { loggedIn: true }
    const info = await gskLoginInfo()
    return info?.email ? { loggedIn: true, email: info.email } : { loggedIn: true }
  })

  core.register('ai:gsk-login', (_input, ctx) => {
    const open = ctx.openExternal ?? options.openExternal
    if (open) ensureGenofficeLogin(open)
  })

  core.register('ai:set-settings', (input, ctx) => {
    const sanitized = sanitizeAiSettings(input)
    if (!sanitized) {
      console.warn('[ai] rejected invalid ai:set-settings payload')
      return
    }
    writeJsonAtomic(options.settingsPath, sanitized, 0o600)
    ctx.broadcast?.('ai:settings-changed', undefined)
  })

  core.register('ai:codex-models', (cliPath) => listCodexModels(sanitizeCliPath(cliPath)))
  core.register('ai:custom-models', (input) => listCustomModelsForIpc(input))

  core.register('ai:stream', async (rawRequest, ctx) => {
    const request = rawRequest as AiStreamRequest
    const settings = requestSettings(request?.settings)
    const requestId = String(request?.requestId ?? '')
    const send = (chunk: AiStreamChunk) => ctx.emit?.('ai:stream-chunk', chunk)
    if (!settings) {
      send({ requestId, type: 'error', error: 'invalid AI settings payload' })
      return
    }
    const key = streamKey(ctx, requestId)
    if (key === null) {
      send({ requestId, type: 'error', error: 'AI streaming requires a caller session.' })
      return
    }
    if (activeStreams.has(key)) {
      send({
        requestId,
        type: 'error',
        error: 'An AI stream with this request ID is already active.',
      })
      return
    }

    const { system, messages: conversation } = request
    const tools = request.tools ?? []
    const maxTokens = request.maxTokens ?? maxOutputTokensOf(settings)
    const provider = settings.provider
    let config = settings.providers?.[provider]
    let gskKey = ''
    if (provider === 'genspark' && config && !config.apiKey) {
      gskKey = gskApiKey()
      config = { ...config, apiKey: gskKey }
    }
    config = config ? resolveProfileCredential(config) : config
    if (!config || (provider !== 'codex' && !config.apiKey)) {
      send({
        requestId,
        type: 'error',
        error: provider === 'genspark' ? messages.gskNotLoggedIn() : messages.noApiKey(provider),
      })
      return
    }
    if (provider !== 'codex' && !config.model) {
      send({ requestId, type: 'error', error: messages.noModel() })
      return
    }

    const controller = new AbortController()
    activeStreams.set(key, controller)
    const abortOnDisconnect = () => controller.abort()
    if (ctx.signal?.aborted) controller.abort()
    else ctx.signal?.addEventListener('abort', abortOnDisconnect, { once: true })
    let lastPing = 0
    const ping = () => {
      const now = Date.now()
      if (now - lastPing < 5_000) return
      lastPing = now
      send({ requestId, type: 'ping' })
    }
    const trace = startAiTrace({
      requestId,
      sessionId: request.sessionId,
      source: typeof ctx.meta?.url === 'string' ? ctx.meta.url : ctx.transport,
      provider,
      model: config.model,
      maxTokens,
      system,
      messages: conversation,
      tools,
    })

    try {
      let stopReason: string | undefined
      await streamForProvider(provider, config, system, conversation, tools, maxTokens, {
        ...(request.sessionId ? { sessionId: request.sessionId } : {}),
        signal: controller.signal,
        onDelta: (text) => {
          trace?.onDelta(text)
          send({ requestId, type: 'delta', text })
        },
        onReasoningDelta: (text) => {
          trace?.onReasoningDelta(text)
          send({ requestId, type: 'reasoning', text })
        },
        onToolCall: (toolCall) => {
          trace?.onToolCall(toolCall)
          send({ requestId, type: 'tool-call', toolCall })
        },
        onActivity: ping,
        onStopReason: (reason) => {
          stopReason = reason
          trace?.onStopReason(reason)
        },
        onUsage: (usage) => {
          trace?.onUsage(usage)
          send({ requestId, type: 'usage', usage })
        },
      })
      trace?.finish()
      send(
        stopReason === undefined
          ? { requestId, type: 'done' }
          : { requestId, type: 'done', stopReason },
      )
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      trace?.finish(controller.signal.aborted ? 'aborted' : message)
      if (controller.signal.aborted) {
        send({ requestId, type: 'done' })
      } else {
        noteGskCallFailure(gskKey, error)
        send({
          requestId,
          type: 'error',
          error: isAiOverloadedError(error)
            ? messages.busy()
            : isAiRegionBlockedError(error)
              ? messages.region()
              : message,
          ...(error instanceof AiTimeoutError
            ? { errorCode: 'timeout' as const }
            : error instanceof AiCreditsError
              ? { errorCode: 'credits' as const }
              : isAiNetworkError(error)
                ? { errorCode: 'network' as const }
                : isAiOverloadedError(error)
                  ? { errorCode: 'overloaded' as const }
                  : isAiRegionBlockedError(error)
                    ? { errorCode: 'region' as const }
                    : {}),
        })
      }
    } finally {
      ctx.signal?.removeEventListener('abort', abortOnDisconnect)
      if (activeStreams.get(key) === controller) activeStreams.delete(key)
    }
  })

  core.register('ai:stream-cancel', (input, ctx) => {
    const requestId = Array.isArray(input) ? input[0] : input
    const key = streamKey(ctx, String(requestId ?? ''))
    if (key !== null) activeStreams.get(key)?.abort()
  })

  core.register('ai:web-search', async (input) => {
    const [query, maxResults] = requestArgs(input)
    try {
      return await webSearchTool(
        options.settingsPath,
        String(query ?? ''),
        typeof maxResults === 'number' ? maxResults : 6,
      )
    } catch (error) {
      return { results: [], method: 'error', error: String(error) }
    }
  })

  core.register('ai:image-search', async (input) => {
    const [query, maxResults] = requestArgs(input)
    try {
      return await imageSearchTool(
        options.settingsPath,
        String(query ?? ''),
        typeof maxResults === 'number' ? maxResults : 8,
      )
    } catch (error) {
      return { images: [], method: 'error', error: String(error) }
    }
  })

  core.register('ai:search-test', (input) => {
    const { provider, apiKey } = (input ?? {}) as {
      provider?: AiSearchProviderId
      apiKey?: string
    }
    if (!provider || provider === 'genspark') {
      return hasGskAuth() ? { ok: true } : { ok: false, error: messages.gskNotLoggedIn() }
    }
    return testSearchProvider(provider, String(apiKey ?? ''))
  })

  core.register('ai:media-test', (input) => {
    const { provider, config } = (input ?? {}) as {
      provider?: AiMediaProviderId
      config?: AiMediaProviderConfig
    }
    if (!provider || provider === 'genspark') {
      return hasGskAuth() ? { ok: true } : { ok: false, error: messages.gskNotLoggedIn() }
    }
    if (!config) return { ok: false, error: 'No media provider configuration' }
    return testMediaProvider(provider, config)
  })

  core.register('ai:chat', async (rawRequest) => {
    const request = rawRequest as AiChatRequest
    const settings = requestSettings(request?.settings)
    if (!settings) return { ok: false, error: 'invalid AI settings payload' }
    const { system, user } = request
    const provider = settings.provider
    let config = settings.providers?.[provider]
    let gskKey = ''
    if (provider === 'genspark' && config && !config.apiKey) {
      gskKey = gskApiKey()
      config = { ...config, apiKey: gskKey }
    }
    config = config ? resolveProfileCredential(config) : config
    if (!config || (provider !== 'codex' && !config.apiKey)) {
      return {
        ok: false,
        error: provider === 'genspark' ? messages.gskNotLoggedIn() : messages.noApiKey(provider),
      }
    }
    if (provider !== 'codex' && !config.model) return { ok: false, error: messages.noModel() }
    try {
      const result = await chatForProvider(provider, config, system, user)
      if (!result.ok && isAiOverloadedError(result.error)) {
        return { ok: false, error: messages.busy() }
      }
      if (!result.ok && isAiRegionBlockedError(result.error)) {
        return { ok: false, error: messages.region() }
      }
      if (!result.ok) noteGskCallFailure(gskKey, result.error)
      return result
    } catch (error) {
      noteGskCallFailure(gskKey, error)
      return {
        ok: false,
        error: isAiOverloadedError(error)
          ? messages.busy()
          : isAiRegionBlockedError(error)
            ? messages.region()
            : String(error),
      }
    }
  })
}
