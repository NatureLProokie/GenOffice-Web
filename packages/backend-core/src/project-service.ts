import { isHiddenExportPath } from '@genoffice/electron-utils/headless-mode'
import type { ApiContext } from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { ProjectStore } from '@genoffice/project-store'

export interface ProjectServiceOptions {
  userDataDir: string
  resolveSessionPath?: (context: ApiContext, sessionId: string) => string | null
}

/** Project history is shared by all transports and follows committed file moves. */
export function registerProjectService(
  core: BackendCore,
  options: ProjectServiceOptions,
): ProjectStore {
  const store = new ProjectStore(options.userDataDir)
  core.paths.observe(function* () {
    for (const path of store.knownFilePaths()) {
      yield { path, move: (target: string) => store.fileRenamed(path, target) }
    }
  })

  core.register('project:resolveChat', (args, ctx) => {
    store.ensureDefaultProject()
    let filePath = args.filePath
    if (!filePath && args.sessionId) {
      filePath = options.resolveSessionPath?.(ctx, args.sessionId) ?? null
    }
    if (!filePath || isHiddenExportPath(filePath)) {
      return {
        projectId: 'default',
        chatId: args.tempChatId ?? `unsaved-${Date.now()}`,
      }
    }
    return store.resolveChatForFile(filePath)
  })

  core.register('project:appendChat', (args) => {
    if (args.role !== 'user' && args.role !== 'assistant') {
      throw new Error(`Invalid chat role: ${String(args.role)}`)
    }
    if (typeof args.text !== 'string' || args.text.length > 200_000) {
      throw new Error('Invalid chat text: must be a string up to 200000 chars')
    }
    if (args.tools && !Array.isArray(args.tools)) throw new Error('Invalid chat tools')
    if (args.attachments && !Array.isArray(args.attachments)) {
      throw new Error('Invalid chat attachments')
    }

    const message: Parameters<ProjectStore['appendChatMessage']>[2] = {
      role: args.role,
      text: args.text,
    }
    if (args.tools) message.tools = args.tools
    if (args.attachments) message.attachments = args.attachments
    if (args.scope) message.scope = args.scope
    store.appendChatMessage(args.projectId, args.chatId, message)
  })

  core.register('project:loadChat', (args) =>
    store.loadChat(args.projectId, args.chatId, args.limit ?? 200),
  )
  core.register('project:rebindChat', (args, ctx) => {
    let filePath = args.newFilePath ?? null
    if (!filePath && args.sessionId) {
      filePath = options.resolveSessionPath?.(ctx, args.sessionId) ?? null
    }
    if (filePath) return store.rebindChatToFile(args.projectId, args.tempChatId, filePath)
    if (args.newChatId) store.rebindChat(args.projectId, args.tempChatId, args.newChatId)
    return { projectId: args.projectId, chatId: args.newChatId ?? args.tempChatId }
  })
  core.register('project:listChats', (args) => store.listChats(args.projectId))
  core.register('project:deleteChat', (args) => store.deleteChat(args.projectId, args.chatId))

  return store
}
