import type { ApiContext, ApiMessageBoxOptions } from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { rendererStateKey } from './renderer-state-key'

export interface DocsCloseState {
  dirty: boolean
  autoSave: boolean
  filePath?: string | null
  unresponsive?: boolean
}

export interface DocsCloseLabels {
  unsaved: string
  unsavedDetail: string
  noReply: string
  noReplyDetail: string
  save: string
  discard: string
  cancel: string
  closeAnyway: string
}

const defaultLabels: DocsCloseLabels = {
  unsaved: 'This document has unsaved changes.',
  unsavedDetail: 'Save your changes before continuing?',
  noReply: 'The document is not responding and may have unsaved changes.',
  noReplyDetail: 'Saving is unavailable until the editor responds.',
  save: 'Save',
  discard: "Don't Save",
  cancel: 'Cancel',
  closeAnyway: 'Close Anyway',
}

/** One confirmation policy shared by native close guards and browser replacements. */
export async function confirmDocsClose(host: {
  query(): Promise<DocsCloseState>
  save(): Promise<boolean>
  discard(path: string): void | Promise<void>
  prompt(options: ApiMessageBoxOptions): Promise<{ response: number }>
  labels?: DocsCloseLabels
  canceled?(): boolean
}): Promise<boolean> {
  const labels = host.labels ?? defaultLabels
  const state = await host.query()
  if (host.canceled?.()) return false
  if (!state.dirty) return true
  if (state.unresponsive) {
    const answer = await host.prompt({
      type: 'warning',
      message: labels.noReply,
      detail: labels.noReplyDetail,
      buttons: [labels.closeAnyway, labels.cancel],
      defaultId: 1,
      cancelId: 1,
    })
    return !host.canceled?.() && answer.response === 0
  }
  if (state.autoSave && (await host.save())) return !host.canceled?.()
  if (host.canceled?.()) return false
  const answer = await host.prompt({
    type: 'warning',
    message: labels.unsaved,
    detail: labels.unsavedDetail,
    buttons: [labels.save, labels.discard, labels.cancel],
    defaultId: 0,
    cancelId: 2,
  })
  if (host.canceled?.()) return false
  if (answer.response === 1) {
    if (state.filePath) await host.discard(state.filePath)
    return true
  }
  if (answer.response !== 0) return false
  return (await host.save()) && !host.canceled?.()
}

export function registerDocsCloseService(
  core: BackendCore,
  options: {
    discard(context: ApiContext, path: string): void | Promise<void>
    labels?: () => DocsCloseLabels
    queryTimeoutMs?: number
    saveTimeoutMs?: number
  },
): { confirm(context: ApiContext): Promise<boolean>; query(context:ApiContext):Promise<DocsCloseState> } {
  const checks = new Map<string, (state: DocsCloseState) => void>()
  const saves = new Map<string, (ok: boolean) => void>()
  const pending = new Map<string, Promise<boolean>>()
  function wait<T>(
    context: ApiContext,
    key: string,
    map: Map<string, (value: T) => void>,
    channel: string,
    timeout: number,
    fallback: T,
  ): Promise<T> {
    return new Promise<T>((resolve) => {
      const finish = (value: T): void => {
        clearTimeout(timer)
        context.signal?.removeEventListener('abort', abort)
        if (map.get(key) === finish) map.delete(key)
        resolve(value)
      }
      const abort = (): void => finish(fallback)
      const timer = setTimeout(abort, timeout)
      map.set(key, finish)
      context.signal?.addEventListener('abort', abort, { once: true })
      if (context.signal?.aborted || !context.emit) abort()
      else {
        try {
          context.emit(channel, undefined)
        } catch {
          abort()
        }
      }
    })
  }
  core.register('docs:close-check-result', (raw, context) => {
    const key = rendererStateKey(context)
    if (!key) return
    const state = raw as Partial<DocsCloseState> | null
    checks.get(key)?.({
      dirty: state?.dirty === true,
      autoSave: state?.autoSave === true,
      filePath: typeof state?.filePath === 'string' ? state.filePath : null,
    })
  })
  core.register('docs:close-save-result', (raw, context) => {
    const key = rendererStateKey(context)
    if (key) saves.get(key)?.(raw === true)
  })
  // Quit checks and a tab close can ask the same renderer for state concurrently.
  const queries = new Map<string,Promise<DocsCloseState>>()
  function query(context:ApiContext):Promise<DocsCloseState>{
    const key=rendererStateKey(context)
    const fallback={dirty:true,autoSave:false,unresponsive:true}
    if(!key)return Promise.resolve(fallback)
    const pendingQuery=queries.get(key)
    if(pendingQuery)return pendingQuery
    const request=wait<DocsCloseState>(context,key,checks,'docs:close-check',options.queryTimeoutMs??2000,fallback).finally(()=>queries.delete(key))
    queries.set(key,request)
    return request
  }
  const confirm = (_raw: unknown, context: ApiContext): Promise<boolean> | boolean => {
    const key = rendererStateKey(context)
    if (!key || !context.emit || !context.dialog || context.signal?.aborted) return false
    const existing = pending.get(key)
    if (existing) return existing
    const request = confirmDocsClose({
      query:()=>query(context),
      save: () =>
        wait(
          context,
          key,
          saves,
          'docs:close-save-request',
          options.saveTimeoutMs ?? 120_000,
          false,
        ),
      discard: (path) => options.discard(context, path),
      prompt: (value) => context.dialog!.showMessageBox(value),
      labels: options.labels?.(),
      canceled: () => context.signal?.aborted === true,
    }).finally(() => pending.delete(key))
    pending.set(key, request)
    return request
  }
  core.register('docs:confirm-document-replace', confirm)
  return { query, confirm: (context) => Promise.resolve(confirm(undefined, context)) }
}
