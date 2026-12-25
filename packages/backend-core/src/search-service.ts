import { OPENABLE_FAMILIES } from '@genoffice/electron-utils/openable-files'
import {
  HOME_CHANNELS,
  type FileSearchPage,
  type FileSearchQuery,
  type FileSearchRerank,
  type FileSearchSettings,
} from '@genoffice/api-contract'
import { readAppSettings, writeAppSetting } from './settings'
import { FileIndexer } from './file-index/indexer'
import { FileIndexStore } from './file-index/store'
import {
  normalizeFileSearchSettings,
  probeDecision,
  SearchReranker,
} from './file-index/rerank'
import type { BackendCore } from './core'

export interface SearchServiceDeps {
  settingsPath: string
  /** path of the SQLite index (userData/file-index.db) */
  indexPath: string
  /** bundled worker-thread entry path */
  workerPath: string
  roots: () => readonly string[]
  extraPaths: () => readonly string[]
  excludedFolders?: () => readonly string[]
  starredPaths: () => readonly string[]
  /** optional warning sink when the index cannot open */
  warn?: (message: string, error: unknown) => void
}

export interface SearchService {
  readSettings(): FileSearchSettings
  refresh(): void
  refreshIfStale(maxAgeMs: number): void
  search(raw: unknown): FileSearchPage
  rerank(raw: unknown): Promise<FileSearchRerank | null>
  /** raw store hits for the knowledge-base channel */
  searchPool(
    q: string,
    limit: number,
  ): ReadonlyArray<{ path: string; name: string; ext: string; snippetText?: string }>
  close(): void
}

export function registerSearchService(core: BackendCore, deps: SearchServiceDeps): SearchService {
  let store: FileIndexStore | null = null
  let indexer: FileIndexer | null = null
  let reranker: SearchReranker | null = null

  const readSettings = (): FileSearchSettings =>
    normalizeFileSearchSettings(readAppSettings(deps.settingsPath).fileSearch)

  const ensureIndexer = (): FileIndexer | null => {
    if (indexer) return indexer
    try {
      store = new FileIndexStore(deps.indexPath)
    } catch (error) {
      deps.warn?.(
        '[file-index] unavailable:',
        error instanceof Error ? error.message : String(error),
      )
      return null
    }
    indexer = new FileIndexer(store, deps.workerPath, {
      roots: deps.roots,
      extraPaths: deps.extraPaths,
      excludedFolders: deps.excludedFolders,
    })
    return indexer
  }

  const search = (raw: unknown): FileSearchPage => {
    const query = (raw && typeof raw === 'object' ? raw : {}) as Partial<FileSearchQuery>
    const activeIndexer = ensureIndexer()
    if (!activeIndexer || !store) {
      return { hits: [], total: 0, index: { indexed: 0, pending: 0, scanning: false } }
    }
    activeIndexer.refreshIfStale(60_000)
    const q = typeof query.q === 'string' ? query.q.trim().slice(0, 200) : ''
    const filter = typeof query.ext === 'string' ? query.ext : ''
    const exts =
      filter && filter !== 'all'
        ? ((OPENABLE_FAMILIES as Record<string, readonly string[]>)[filter] ?? [filter])
        : undefined
    const offset = Number.isFinite(query.offset) ? Math.max(0, Math.floor(query.offset!)) : 0
    const limit = Number.isFinite(query.limit) ? Math.max(0, Math.floor(query.limit!)) : 50
    const starred = new Set(deps.starredPaths())
    const result = q ? store.search(q, { exts, offset, limit }) : { hits: [], total: 0 }
    return {
      hits: result.hits.map((h) => ({ ...h, starred: starred.has(h.path) })),
      total: result.total,
      index: activeIndexer.progress(),
    }
  }

  const rerank = async (raw: unknown): Promise<FileSearchRerank | null> => {
    const settings = readSettings()
    if (!settings.rerank) return null
    const query = (raw && typeof raw === 'object' ? raw : {}) as { q?: unknown; paths?: unknown }
    const q = typeof query.q === 'string' ? query.q.trim().slice(0, 200) : ''
    const paths = Array.isArray(query.paths)
      ? query.paths.filter((p): p is string => typeof p === 'string').slice(0, 20)
      : []
    if (!q || paths.length < 2 || !ensureIndexer() || !store) return null
    reranker ??= new SearchReranker(store)
    return reranker.rerank(q, paths, settings)
  }

  core.register(HOME_CHANNELS.searchFiles, search)
  core.register(HOME_CHANNELS.rerankSearch, rerank)
  core.register(HOME_CHANNELS.getFileSearchSettings, readSettings)
  core.register(HOME_CHANNELS.setFileSearchSettings, (raw) => {
    const current = readSettings()
    const patch = (raw && typeof raw === 'object' ? raw : {}) as Partial<FileSearchSettings>
    const next = normalizeFileSearchSettings({
      ...current,
      ...patch,
      keys: { ...current.keys, ...(patch.keys ?? {}) },
    })
    writeAppSetting(deps.settingsPath, 'fileSearch', next)
    return next
  })
  core.register(HOME_CHANNELS.testFileSearchRerank, (input) =>
    probeDecision(normalizeFileSearchSettings(input)),
  )

  return {
    readSettings,
    refresh: () => ensureIndexer()?.refresh(),
    refreshIfStale: (maxAgeMs) => ensureIndexer()?.refreshIfStale(maxAgeMs),
    search,
    rerank,
    searchPool: (q, limit) => {
      const activeStore = store
      if (!activeStore) return []
      ensureIndexer()?.refreshIfStale(60_000)
      return activeStore.search(q, { limit }).hits.map((h) => ({
        path: h.path,
        name: h.name,
        ext: h.ext,
        snippetText: (h.snippet ?? []).map((part) => part.text).join(''),
      }))
    },
    close: () => {
      indexer?.stop()
      store?.close()
      indexer = null
      store = null
      reranker = null
    },
  }
}