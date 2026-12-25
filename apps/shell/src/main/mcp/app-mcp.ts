import { createMcpRuntime } from '@genoffice/backend-core/mcp/app-mcp'
export type { McpRuntimeDeps, McpSettings, McpStatus } from '@genoffice/backend-core/mcp/app-mcp'

export const {
  configureMcpRuntime, mcpLogFilePath, getMcpRecentLogs, clearMcpLogs, revealMcpLogFile,
  startMcpFromSettings, applyMcpSettings, stopMcp, stopMcpSync, mcpStatus,
} = createMcpRuntime()
