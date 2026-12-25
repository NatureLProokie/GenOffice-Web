import type { ApiContext, BackendCoreLike } from '@genoffice/api-contract'

/**
 * Electron IPC adapter: binds every backend-core method to the same channel
 * name on ipcMain and forwards invokes into the transport-neutral core. Desktop
 * renderers and existing preloads keep calling ipcRenderer.invoke unchanged.
 */

export interface ElectronIpcEventLike {
  sender?: {
    id?: number
    isDestroyed?: () => boolean
    send?: (channel: string, ...args: unknown[]) => void
    getURL?: () => string
    printToPDF?: (options: {
      printBackground: boolean
      pageSize: { width: number; height: number }
      margins: { top: number; bottom: number; left: number; right: number }
      scale?: number
    }) => Promise<Uint8Array>
    once?: (event: 'destroyed', listener: () => void) => void
    removeListener?: (event: 'destroyed', listener: () => void) => void
    mainFrame?: unknown
  }
  senderFrame?: unknown
}

export interface ElectronIpcMainLike {
  handle(
    channel: string,
    listener: (event: ElectronIpcEventLike, ...args: unknown[]) => unknown,
  ): void
  removeHandler?(channel: string): void
  on?(channel: string, listener: ElectronSendListener): void
  removeListener?(channel: string, listener: ElectronSendListener): void
}

type ElectronSendListener = (event: ElectronIpcEventLike, ...args: unknown[]) => void

/** The preload uses send for notifications: dispatch immediately, without an invoke reply. */
export const ELECTRON_SEND_CHANNELS = new Set([
  'html:preview-update',
  'html:ack-file-changed-on-disk',
  'markdown:ack-file-changed-on-disk',
  'pdf:release-certificate',
  'pdf:dirty-changed',
  'pdf:save-as-result',
  'whiteboard:copy-objects',
  'whiteboard:update',
  'whiteboard:open-link',
  'whiteboard:ops-applied',
])

export interface AttachElectronBackendOptions {
  core: BackendCoreLike
  ipcMain: ElectronIpcMainLike
  /** fallback when the core does not expose methods() */
  methods?: readonly string[]
  /** Restrict Electron ownership to methods with desktop-compatible behavior. */
  includeMethods?: readonly string[]
  /** extra context merged into every dispatch (e.g. window/provider info) */
  context?: Omit<ApiContext, 'transport' | 'senderId'>
  /** per-invoke context derived from the calling renderer or its host window */
  contextForEvent?: (event: ElectronIpcEventLike) => Omit<ApiContext, 'transport' | 'senderId'>
  /** Silently drop notifications from detached views and non-owner frames. */
  acceptSend?: (event: ElectronIpcEventLike) => boolean
}

/** IPC args are `[...params]`; every contract method takes at most one param object. */
function paramsFromArgs(args: unknown[]): unknown {
  return args.length <= 1 ? args[0] : args
}

export function attachElectronBackend(options: AttachElectronBackendOptions): {
  channels: string[]
  detach(): void
} {
  const { core, ipcMain } = options
  const registeredMethods = core.methods?.() ?? options.methods ?? []
  const includedMethods = options.includeMethods ? new Set(options.includeMethods) : null
  const channels = registeredMethods.filter(
    (method) => !includedMethods || includedMethods.has(method),
  )
  // Electron accepts direct values and promises. Keep synchronous dispatch for local editor calls.
  const invoke = core.invokeSync?.bind(core) ?? core.invoke.bind(core)
  const senderControllers = new WeakMap<object, AbortController>()
  const listeners = new Map<string, ElectronSendListener>()

  for (const method of channels) {
    const dispatch = (event: ElectronIpcEventLike, ...args: unknown[]) => {
      const sender = event?.sender
      const senderId = sender?.id
      const printToPDF = sender?.printToPDF
      let controller: AbortController
      if (sender) {
        const existing = senderControllers.get(sender)
        if (existing) {
          controller = existing
        } else {
          controller = new AbortController()
          senderControllers.set(sender, controller)
          sender.once?.('destroyed', () => controller.abort())
        }
        if (sender.isDestroyed?.()) controller.abort()
      } else {
        controller = new AbortController()
      }
      const emit =
        typeof sender?.send === 'function'
          ? (channel: string, payload: unknown) => {
              if (!sender.isDestroyed?.()) sender.send?.(channel, payload)
            }
          : undefined
      const context = {
        ...options.context,
        ...options.contextForEvent?.(event),
      }
      return invoke(method, paramsFromArgs(args), {
        ...context,
        transport: 'electron',
        ...(typeof senderId === 'number' ? { senderId } : {}),
        ...(typeof sender?.getURL === 'function'
          ? { meta: { ...context?.meta, url: sender.getURL() } }
          : {}),
        ...(emit ? { emit: context?.emit ?? emit } : {}),
        signal: controller.signal,
        ...(typeof printToPDF === 'function'
          ? {
              printPdf: async (request: {
                widthTwips: number
                heightTwips: number
                scale?: number
              }) => {
                const data = await printToPDF.call(sender, {
                  printBackground: true,
                  pageSize: {
                    width: request.widthTwips / 1440,
                    height: request.heightTwips / 1440,
                  },
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  ...(typeof request.scale === 'number' &&
                  Number.isFinite(request.scale) &&
                  request.scale !== 1
                    ? { scale: request.scale }
                    : {}),
                })
                return new Uint8Array(data)
              },
            }
          : {}),
      })
    }
    if (ELECTRON_SEND_CHANNELS.has(method)) {
      if (!ipcMain.on) throw new Error('Missing ipcMain.on for ' + method)
      const listener: ElectronSendListener = (event, ...args) => {
        try {
          if (options.acceptSend && !options.acceptSend(event)) return
          void Promise.resolve(dispatch(event, ...args)).catch(console.error)
        } catch (error) {
          console.error(error)
        }
      }
      listeners.set(method, listener)
      ipcMain.on(method, listener)
    } else {
      ipcMain.handle(method, (event, ...args) => {
        try {
          return dispatch(event, ...args)
        } catch (error) {
          return Promise.reject(error)
        }
      })
    }
  }

  return {
    channels,
    detach: () => {
      for (const method of channels) {
        const listener = listeners.get(method)
        if (listener) ipcMain.removeListener?.(method, listener)
        else ipcMain.removeHandler?.(method)
      }
    },
  }
}
