import { describe, expect, it } from 'vitest'
import type { ApiContext } from '@genoffice/api-contract'
import { BackendCore } from '../src/core'
import { registerZoteroCommandService } from '../src/zotero-command-service'

function setup(timeoutMs = 1000) {
  const core = new BackendCore()
  let answer: unknown
  let closes = 0
  registerZoteroCommandService(core, {
    timeoutMs,
    createClient: () => ({
      run: async (_command, handle) => {
        answer = await handle({ command: 'Document_getFields', args: [] })
      },
      close: () => {
        closes++
      },
    }),
  })
  return { core, answer: () => answer, closes: () => closes }
}

describe('shared Zotero command bridge', () => {
  it('rejects forged replies across callers and transports, then accepts the owner reply', async () => {
    const test = setup()
    let requestId = ''
    const owner: ApiContext = {
      transport: 'web',
      senderId: 7,
      emit: (_channel, value) => {
        requestId = (value as { requestId: string }).requestId
      },
    }
    const running = test.core.invoke('zotero:command', 'refresh', owner)
    expect(requestId).not.toBe('')
    const response = { requestId, ok: true, result: ['field'] }
    await test.core.invoke('zotero:respond', response, { transport: 'electron', senderId: 7 })
    await test.core.invoke('zotero:respond', response, { transport: 'web', senderId: 8 })
    expect(test.answer()).toBeUndefined()
    await expect(test.core.invoke('zotero:command', 'refresh', owner)).resolves.toMatchObject({
      ok: false,
      error: 'A Zotero operation is already running',
    })
    await test.core.invoke('zotero:respond', response, owner)
    await expect(running).resolves.toEqual({ ok: true })
    expect(test.answer()).toEqual(['field'])
    expect(test.closes()).toBe(1)
    await test.core.invoke('zotero:respond', response, owner)
  })

  it('releases a command on disconnect and allows a fresh command for the same caller', async () => {
    const test = setup()
    const controller = new AbortController()
    const context: ApiContext = {
      transport: 'web',
      senderId: 1,
      signal: controller.signal,
      emit: () => {},
    }
    const running = test.core.invoke('zotero:command', 'refresh', context)
    controller.abort()
    await expect(running).resolves.toMatchObject({ ok: false, error: 'The document was closed' })
    expect(test.closes()).toBeGreaterThan(0)
    const fresh: ApiContext = {
      transport: 'web',
      senderId: 1,
      emit: (_channel, value) => {
        const requestId = (value as { requestId: string }).requestId
        void test.core.invoke('zotero:respond', { requestId, ok: true, result: [] }, fresh)
      },
    }
    await expect(test.core.invoke('zotero:command', 'refresh', fresh)).resolves.toEqual({
      ok: true,
    })
  })

  it('expires missing replies and propagates renderer failures', async () => {
    const test = setup(5)
    await expect(
      test.core.invoke('zotero:command', 'refresh', {
        transport: 'web',
        senderId: 1,
        emit: () => {},
      }),
    ).resolves.toMatchObject({ ok: false, error: 'Timed out handling Document_getFields' })
    const context: ApiContext = {
      transport: 'web',
      senderId: 1,
      emit: (_channel, value) => {
        void test.core.invoke(
          'zotero:respond',
          {
            requestId: (value as { requestId: string }).requestId,
            ok: false,
            error: 'Document replaced',
          },
          context,
        )
      },
    }
    await expect(test.core.invoke('zotero:command', 'refresh', context)).resolves.toMatchObject({
      ok: false,
      error: 'Document replaced',
    })
  })

  it('validates commands and requires a live caller', async () => {
    const test = setup()
    await expect(test.core.invoke('zotero:command', 'shell')).resolves.toMatchObject({
      ok: false,
      errorCode: 'unsupported-command',
    })
    await expect(test.core.invoke('zotero:command', 'refresh')).resolves.toMatchObject({
      ok: false,
      errorCode: 'operation-failed',
    })
    const controller = new AbortController()
    controller.abort()
    await expect(
      test.core.invoke('zotero:command', 'refresh', {
        transport: 'web',
        senderId: 1,
        emit: () => {},
        signal: controller.signal,
      }),
    ).resolves.toMatchObject({ ok: false, error: 'The document was closed' })
    expect(test.closes()).toBe(0)
  })
})
