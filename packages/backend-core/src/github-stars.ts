import { HOME_CHANNELS } from '@genoffice/api-contract'
import type { BackendCore } from './core'

/** Stargazer count for the settings About pane, cached per session. */
export interface GithubStarsDeps {
  fetchImpl?: typeof fetch
  url?: string
  timeoutMs?: number
}

export interface GithubStarsService {
  fetch(): Promise<number | null>
}

export function createGithubStarsService(deps: GithubStarsDeps = {}): GithubStarsService {
  let cached: number | null = null
  const doFetch = deps.fetchImpl ?? fetch
  const url = deps.url ?? 'https://api.github.com/repos/genspark-ai/genoffice'
  return {
    async fetch() {
      if (cached !== null) return cached
      try {
        const response = await doFetch(url, {
          headers: { Accept: 'application/vnd.github+json' },
          signal: AbortSignal.timeout(deps.timeoutMs ?? 5000),
        })
        if (!response.ok) return null
        const body: unknown = await response.json()
        const count = (body as { stargazers_count?: unknown }).stargazers_count
        if (typeof count !== 'number' || !Number.isFinite(count)) return null
        cached = count
        return count
      } catch {
        return null
      }
    },
  }
}

export function registerGithubStars(core: BackendCore, service: GithubStarsService): void {
  core.register(HOME_CHANNELS.githubStars, () => service.fetch())
}