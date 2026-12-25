import { describe, expect, it, vi } from 'vitest'
import type { ApiContext } from '@genoffice/api-contract'
import { BackendCore } from '../src/core'
import { confirmDocsClose, registerDocsCloseService } from '../src/docs-close-service'

describe('Docs close confirmation policy', () => {
  it('proceeds immediately for a clean document', async () => {
    const prompt = vi.fn()
    const result = await confirmDocsClose({
      query: async () => ({ dirty: false, autoSave: false }),
      save: async () => false,
      discard: () => {},
      prompt,
    })
    expect(result).toBe(true)
    expect(prompt).not.toHaveBeenCalled()
  })

  it('tries autosave first, then honors discard and cancel choices', async () => {
    const discarded: string[] = []
    const prompt = vi.fn(async () => ({ response: 1 }))
    await expect(
      confirmDocsClose({
        query: async () => ({ dirty: true, autoSave: true, filePath: '/doc.docx' }),
        save: async () => false,
        discard: (path) => {
          discarded.push(path)
        },
        prompt,
      }),
    ).resolves.toBe(true)
    expect(discarded).toEqual(['/doc.docx'])
    expect(prompt).toHaveBeenCalledTimes(1)
    prompt.mockResolvedValue({ response: 2 })
    await expect(
      confirmDocsClose({
        query: async () => ({ dirty: true, autoSave: false }),
        save: async () => true,
        discard: () => {},
        prompt,
      }),
    ).resolves.toBe(false)
  })

  it('waits for a renderer reply and keeps close prompts isolated by session', async () => {
    const core = new BackendCore()
    registerDocsCloseService(core, { discard: () => {}, queryTimeoutMs: 200, saveTimeoutMs: 200 })
    const contexts: ApiContext[] = []
    const makeContext = (sessionId: string): ApiContext => ({
      transport: 'web',
      sessionId,
      emit: (channel) => {
        if (channel === 'docs:close-check') contexts.push(makeContext(sessionId))
      },
      dialog: {
        showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
        showSaveDialog: async () => ({ canceled: true }),
        showMessageBox: async () => ({ response: 2 }),
      },
    })
    const first = makeContext('one')
    const second = makeContext('two')
    const firstResult = core.invoke('docs:confirm-document-replace', undefined, first)
    const secondResult = core.invoke('docs:confirm-document-replace', undefined, second)
    await Promise.resolve()
    expect(contexts).toHaveLength(2)
    await core.invoke('docs:close-check-result', { dirty: false, autoSave: false }, contexts[0])
    await expect(firstResult).resolves.toBe(true)
    await core.invoke('docs:close-check-result', { dirty: true, autoSave: false }, contexts[1])
    await expect(secondResult).resolves.toBe(false)
  })
})
