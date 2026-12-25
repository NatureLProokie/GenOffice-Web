import { describe, expect, it } from 'vitest'
import { BackendCore } from '../src/core'
import { registerDocsSpellService } from '../src/docs-spell-service'

function fixture() {
  const core = new BackendCore()
  registerDocsSpellService(core)
  const added: string[] = []
  const removed: string[] = []
  const persisted: string[][] = []
  const context = {
    transport: 'electron' as const,
    senderId: 7,
    spellChecker: {
      addWord: (word: string) => {
        added.push(word)
        return true
      },
      removeWord: (word: string) => {
        removed.push(word)
      },
      replaceMisspelling: () => undefined,
      activeLanguages: () => ['en-US'],
      availableLanguages: () => ['en-US', 'fr'],
      setLanguages: () => undefined,
    },
    persistIgnoredSpellWords: (words: string[]) => {
      persisted.push(words)
    },
  }
  return { core, context, added, removed, persisted }
}

describe('Docs spell service', () => {
  it('validates words and releases Ignore All state for a renderer', async () => {
    const f = fixture()
    expect(await f.core.invoke('docs:spell-ignore-word', ['  wrng  '], f.context)).toBe(true)
    expect(f.added).toEqual(['wrng'])
    expect(f.persisted.at(-1)).toEqual(['wrng'])
    await f.core.invoke('docs:spell-reset-ignored', undefined, f.context)
    expect(f.removed).toEqual(['wrng'])
    expect(f.persisted.at(-1)).toEqual([])
    expect(await f.core.invoke('docs:spell-add-word', ['  '], f.context)).toBe(false)
  })

  it('filters language requests against host languages', async () => {
    const f = fixture()
    expect(await f.core.invoke('docs:spell-set-languages', ['en-US', 'xx'], f.context)).toEqual({
      active: ['en-US'],
      available: ['en-US', 'fr'],
    })
  })

  it('releases ignored words when the renderer context is aborted', async () => {
    const f = fixture()
    const controller = new AbortController()
    await f.core.invoke('docs:spell-ignore-word', ['mistak'], {
      ...f.context,
      signal: controller.signal,
    })
    controller.abort()
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(f.removed).toEqual(['mistak'])
    expect(f.persisted.at(-1)).toEqual([])
  })

  it('keeps a shared ignored word until its last renderer releases it', async () => {
    const f = fixture()
    const secondRenderer = { ...f.context, senderId: 8 }
    await f.core.invoke('docs:spell-ignore-word', ['typo'], f.context)
    await f.core.invoke('docs:spell-ignore-word', ['typo'], secondRenderer)
    await f.core.invoke('docs:spell-reset-ignored', undefined, f.context)
    expect(f.removed).toEqual([])
    await f.core.invoke('docs:spell-reset-ignored', undefined, secondRenderer)
    expect(f.removed).toEqual(['typo'])
  })

  it('temporarily switches Slides spelling language and restores it', async () => {
    const f = fixture()
    const selected: string[][] = []
    const context = {
      ...f.context,
      spellChecker: {
        ...f.context.spellChecker,
        setLanguages: (languages: string[]) => selected.push(languages),
      },
    }
    await f.core.invoke('slides:set-spell-languages', ['fr-CA'], context)
    expect(selected).toEqual([['fr']])
    await f.core.invoke('slides:set-spell-languages', null, context)
    expect(selected).toEqual([['fr'], ['en-US']])
  })

  it('leaves spelling language selection to hosts that follow text language', async () => {
    const f = fixture()
    const selected: string[][] = []
    const context = {
      ...f.context,
      spellChecker: {
        ...f.context.spellChecker,
        followsTextLanguage: false,
        setLanguages: (languages: string[]) => selected.push(languages),
      },
    }
    await f.core.invoke('slides:set-spell-languages', ['fr'], context)
    expect(selected).toEqual([])
  })
})
