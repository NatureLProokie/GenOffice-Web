import type { ApiContext } from '@genoffice/api-contract'
import type { BackendCore } from './core'

function wordFrom(value: unknown): string | null {
  if (typeof value !== 'string') return null
  const word = value.trim()
  return word.length > 0 && word.length <= 256 ? word : null
}

/** Shared validation and per-renderer Ignore All lifetime for Docs spell actions. */
export function registerDocsSpellService(core: BackendCore): void {
  const ignoredByCaller = new Map<string, Set<string>>()
  // Chromium dictionaries are shared across tabs. Serialize updates so a closing
  // tab cannot remove a word while another tab is acquiring or making it permanent.
  let pending: Promise<unknown> = Promise.resolve()
  const serial = <T>(operation: () => Promise<T>): Promise<T> => {
    const result = pending.then(operation)
    pending = result.catch(() => undefined)
    return result
  }
  const cleanupByCaller = new Map<string, () => void>()
  const isIgnored = (word: string): boolean =>
    [...ignoredByCaller.values()].some((words) => words.has(word))
  const callerKey = (ctx: { transport: string; senderId?: number; sessionId?: string }): string =>
    `${ctx.transport}:${ctx.senderId ?? ctx.sessionId ?? 'anonymous'}`
  const persist = async (ctx: ApiContext): Promise<void> => {
    const words = [...new Set([...ignoredByCaller.values()].flatMap((set) => [...set]))].sort()
    await ctx.persistIgnoredSpellWords?.(words)
  }
  const release = async (key: string, ctx: ApiContext): Promise<void> => {
    cleanupByCaller.get(key)?.()
    cleanupByCaller.delete(key)
    const words = ignoredByCaller.get(key)
    if (!words) return
    ignoredByCaller.delete(key)
    for (const word of words) {
      if (!isIgnored(word)) await ctx.spellChecker?.removeWord(word)
    }
    await persist(ctx)
  }

  core.register('docs:spell-ignore-word', (raw, ctx) =>
    serial(async () => {
      const word = wordFrom(Array.isArray(raw) ? raw[0] : raw)
      if (!word || !ctx.spellChecker || ctx.signal?.aborted) return false
      const key = callerKey(ctx)
      const words = ignoredByCaller.get(key) ?? new Set<string>()
      if (words.has(word)) return true
      const added = await ctx.spellChecker.addWord(word)
      if (!added) return false
      if (ctx.signal?.aborted) {
        if (!isIgnored(word)) await ctx.spellChecker.removeWord(word)
        return false
      }
      words.add(word)
      ignoredByCaller.set(key, words)
      if (ctx.signal && !cleanupByCaller.has(key)) {
        const signal = ctx.signal
        const onAbort = () => {
          void serial(() => release(key, ctx)).catch(() => undefined)
        }
        signal.addEventListener('abort', onAbort, { once: true })
        cleanupByCaller.set(key, () => signal.removeEventListener('abort', onAbort))
      }
      await persist(ctx)
      return true
    }),
  )
  core.register('docs:spell-reset-ignored', (_raw, ctx) =>
    serial(() => release(callerKey(ctx), ctx)),
  )
  core.register('docs:spell-add-word', (raw, ctx) =>
    serial(async () => {
      const word = wordFrom(Array.isArray(raw) ? raw[0] : raw)
      if (!word || !ctx.spellChecker) return false
      const added = await ctx.spellChecker.addWord(word)
      if (!added) return false
      for (const words of ignoredByCaller.values()) words.delete(word)
      await persist(ctx)
      return true
    }),
  )
  core.register('docs:spell-replace', async (raw, ctx) => {
    const word = wordFrom(Array.isArray(raw) ? raw[0] : raw)
    if (word) await ctx.spellChecker?.replaceMisspelling(word)
  })
  core.register('docs:spell-languages', (_raw, ctx) => ({
    active: ctx.spellChecker?.activeLanguages() ?? [],
    available: ctx.spellChecker?.availableLanguages() ?? [],
  }))
  core.register('docs:spell-set-languages', (raw, ctx) => {
    const available = [...new Set(ctx.spellChecker?.availableLanguages() ?? [])]
    const requested = Array.isArray(raw) ? raw : []
    const next = requested.filter(
      (lang): lang is string => typeof lang === 'string' && available.includes(lang),
    )
    if (next.length) ctx.spellChecker?.setLanguages(next)
    return { active: ctx.spellChecker?.activeLanguages() ?? [], available }
  })

  const languagesBefore = new Map<string, string[]>()
  core.register('slides:set-spell-languages', (raw, ctx) => {
    const checker = ctx.spellChecker
    if (!checker || checker.followsTextLanguage === false) return
    const scope = `${ctx.transport}:${checker.scopeId ?? 'default'}`
    const known = checker.availableLanguages()
    const wanted = (Array.isArray(raw) ? raw : []).flatMap((tag) => {
      if (typeof tag !== 'string') return []
      const exact = known.find((language) => language.toLowerCase() === tag.toLowerCase())
      const base = known.find(
        (language) => language.toLowerCase() === tag.split('-')[0]!.toLowerCase(),
      )
      return exact ? [exact] : base ? [base] : []
    })
    try {
      if (wanted.length) {
        if (!languagesBefore.has(scope)) languagesBefore.set(scope, checker.activeLanguages())
        checker.setLanguages([...new Set(wanted)])
      } else {
        const previous = languagesBefore.get(scope)
        if (previous) {
          checker.setLanguages(previous)
          languagesBefore.delete(scope)
        }
      }
    } catch {
      // A dictionary rejected by the host leaves its current language intact.
    }
  })
}
