import {
  HOME_CHANNELS,
  type McpSettings,
  type McpStatus,
} from '@genoffice/api-contract'
import { readAppSettings, writeAppSettings } from './settings'
import type { BackendCore } from './core'
import { DEFAULT_MCP_PORT } from './mcp/mcp-server'

/** reads persisted MCP settings from app-settings.json (default off) */
export function readMcpSettings(settingsPath: string): McpSettings {
  const saved = readAppSettings(settingsPath)
  const port = saved.mcpPort
  return {
    enabled: saved.mcpEnabled === true,
    port:
      typeof port === 'number' && Number.isInteger(port) && port > 0 && port < 65536
        ? port
        : DEFAULT_MCP_PORT,
    background: saved.mcpBackground === true,
    logging: saved.mcpLogging === true,
  }
}

/** One server per host. Only desktop hosts can reveal a file in the OS. */
export interface McpRuntime {
  status(): McpStatus
  applySettings(settings: McpSettings): Promise<McpStatus>
  recentLogs(): string[]
  clearLogs(): void
  revealLogFile(): void
  logFilePath(): string | null
  showLogFile?(path: string): void
}

export interface McpServiceDeps {
  settingsPath: string
  runtime: McpRuntime
}

export function registerMcpService(core: BackendCore, deps: McpServiceDeps): void {
  const { settingsPath, runtime } = deps

  core.register(HOME_CHANNELS.getMcpStatus, () => runtime.status())

  core.register(HOME_CHANNELS.setMcpSettings, async (patch): Promise<McpStatus> => {
    if (!patch || typeof patch !== 'object') return runtime.status()
    const request = patch as {
      enabled?: unknown
      port?: unknown
      background?: unknown
      logging?: unknown
    }
    const current = readMcpSettings(settingsPath)
    const enabled = typeof request.enabled === 'boolean' ? request.enabled : current.enabled
    const port =
      typeof request.port === 'number' &&
      Number.isInteger(request.port) &&
      request.port > 0 &&
      request.port < 65536
        ? request.port
        : current.port
    const background =
      typeof request.background === 'boolean' ? request.background : current.background
    const logging = typeof request.logging === 'boolean' ? request.logging : current.logging
    const next: McpSettings = { enabled, port, background, logging }
    writeAppSettings(settingsPath, {
      mcpEnabled: enabled,
      mcpPort: port,
      mcpBackground: background,
      mcpLogging: logging,
    })
    try {
      return await runtime.applySettings(next)
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      return { ...runtime.status(), error: message }
    }
  })

  core.register(HOME_CHANNELS.getMcpLogs, () => runtime.recentLogs())
  core.register(HOME_CHANNELS.clearMcpLogs, () => {
    runtime.clearLogs()
  })
  core.register(HOME_CHANNELS.openMcpLogFile, async (_, context) => {
    runtime.revealLogFile()
    const logPath = runtime.logFilePath()
    if (!logPath) return
    if (context.transport === 'web') await context.openFile?.(logPath)
    else runtime.showLogFile?.(logPath)
  })
}
