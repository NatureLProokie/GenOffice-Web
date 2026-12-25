import { describe, expect, it } from 'vitest'
import { API_METHODS } from '@genoffice/api-contract'
import { BackendCore } from '../src/core'
import { registerKnowledgeBase } from '../src/knowledge-base'

describe('knowledge-base mention grants', () => {
  it('validates the starred corpus and grants the requesting renderer only', async () => {
    const granted: Array<[number | undefined, string | undefined, string]> = []
    const core = new BackendCore()
    registerKnowledgeBase(core, {
      starredPaths: () => ['/corpus/brief.docx'],
      search: () => [],
      grantMention: (context, path) => {
        granted.push([context.senderId, context.sessionId, path])
        return true
      },
    })
    const context = { transport: 'electron' as const, senderId: 31 }

    await expect(
      core.invoke(API_METHODS.kbGrantMention, '/corpus/brief.docx', context),
    ).resolves.toBe(true)
    await expect(
      core.invoke(API_METHODS.kbGrantMention, '/private/secret.docx', context),
    ).resolves.toBe(false)
    await expect(core.invoke(API_METHODS.kbGrantMention, 'x'.repeat(4097), context)).resolves.toBe(
      false,
    )
    await expect(
      core.invoke(API_METHODS.kbGrantMention, '/corpus/brief.docx', { transport: 'direct' }),
    ).resolves.toBe(false)
    await expect(
      core.invoke(API_METHODS.kbGrantMention, '/corpus/brief.docx', {
        transport: 'web',
        sessionId: 'web-tab-a',
      }),
    ).resolves.toBe(true)
    expect(granted).toEqual([
      [31, undefined, '/corpus/brief.docx'],
      [undefined, 'web-tab-a', '/corpus/brief.docx'],
    ])
  })
})
