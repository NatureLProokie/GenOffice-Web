import { BackendCore } from '@genoffice/backend-core/core'
import {
  AI_PROVIDER_CHANNELS,
  registerAiProviderService,
  type AiProviderServiceOptions,
} from '@genoffice/backend-core/ai-provider-service'
import { attachElectronBackend, type AttachElectronBackendOptions } from './index'

export interface AttachElectronAiProviderOptions extends AiProviderServiceOptions {
  ipcMain: AttachElectronBackendOptions['ipcMain']
  context?: AttachElectronBackendOptions['context']
  contextForEvent?: AttachElectronBackendOptions['contextForEvent']
  /** Channels already supplied by the outer shell's shared backend. */
  ownedChannels?: ReadonlySet<string>
}

/** Standalone editors use the same AI service and IPC transport as the shell. */
export function attachElectronAiProvider(options: AttachElectronAiProviderOptions): {
  channels: string[]
  detach(): void
} {
  const includeMethods = AI_PROVIDER_CHANNELS.filter(
    (channel) => !options.ownedChannels?.has(channel),
  )
  if (includeMethods.length === 0) return { channels: [], detach() {} }
  const core = new BackendCore()
  registerAiProviderService(core, options)
  return attachElectronBackend({
    core,
    ipcMain: options.ipcMain,
    ...(options.context ? { context: options.context } : {}),
    ...(options.contextForEvent ? { contextForEvent: options.contextForEvent } : {}),
    includeMethods,
  })
}
