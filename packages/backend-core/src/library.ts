import { existsSync, readFileSync } from 'node:fs'
import { writeJsonAtomic } from '@genoffice/electron-utils/atomic-write'
import { isHiddenExportPath } from '@genoffice/electron-utils/headless-mode'
import { isUnderExcludedFolder, readExcludedFolders } from '@genoffice/electron-utils/excluded-folders'
import { readAppSettings } from './settings'
import {
  addStarredItems,
  assignStarredGroup,
  dropStarredItems,
  readStarredItems,
  renameStarredItem,
  starredGroupMap,
  starredGroupNames,
  toggleStarredItem,
  writeStarredItems,
  type StarredItem,
} from './starred-files'

/**
 * Persistent file-library state (recent.json + starred.json + the
 * app-settings.json keys that filter them). Pure Node: the shell passes its
 * userData paths and an optional change hook so menu rebuilds stay with the
 * caller; a standalone service uses a plain directory.
 */

const RECENT_LIMIT = 100

export interface LibraryPaths {
  recentPath: string
  starredPath: string
  settingsPath: string
}

export interface LibraryHooks {
  /** recents or stars changed on disk (shell rebuilds the File > Open Recent menu) */
  onChanged?: (kind: 'recent' | 'starred') => void
}

export interface LibraryStore {
  readRecentFiles(): string[]
  recordRecentFile(filePath: string): void
  removeRecentFiles(filePaths: readonly string[]): void
  replaceRecentFile(oldPath: string, newPath: string): void

  readStarredItems(): StarredItem[]
  readStarredFiles(): string[]
  toggleStarredFile(filePath: string): void
  addStarredFiles(filePaths: readonly string[]): number
  removeStarredFiles(filePaths: readonly string[]): void
  setStarredGroup(filePaths: readonly string[], group: string | null): void
  readStarredGroups(): string[]
  readStarredGroupMap(): Map<string, string>

  readExcludedFolders(): string[]
}

function readJson<T>(path: string, fallback: T): T {
  try {
    if (existsSync(path)) return JSON.parse(readFileSync(path, 'utf-8')) as T
  } catch {
    // corrupted state file: fall back to defaults
  }
  return fallback
}

export function createLibraryStore(paths: LibraryPaths, hooks: LibraryHooks = {}): LibraryStore {
  const excluded = (): string[] => {
    try {
      return readExcludedFolders(readAppSettings(paths.settingsPath))
    } catch {
      return []
    }
  }

  const readRecent = (): string[] => readJson<string[]>(paths.recentPath, [])

  const pushRecent = (filePath: string): void => {
    if (isUnderExcludedFolder(filePath, excluded())) return
    if (isHiddenExportPath(filePath)) return
    const recent = readRecent()
    if (recent[0] === filePath) return
    const next = [filePath, ...recent.filter((p) => p !== filePath)].slice(0, RECENT_LIMIT)
    try {
      writeJsonAtomic(paths.recentPath, next)
    } catch (err) {
      console.warn('[library] recent.json write failed:', err)
    }
    hooks.onChanged?.('recent')
  }

  const readStarred = (): StarredItem[] => readStarredItems(paths.starredPath)

  return {
    readRecentFiles: () => {
      const list = readRecent()
      const excludedPaths = excluded()
      return excludedPaths.length === 0
        ? list
        : list.filter((p) => !isUnderExcludedFolder(p, excludedPaths))
    },
    recordRecentFile: pushRecent,
    removeRecentFiles: (filePaths) => {
      const drop = new Set(filePaths)
      writeJsonAtomic(
        paths.recentPath,
        readRecent().filter((p) => !drop.has(p)),
      )
      hooks.onChanged?.('recent')
    },
    replaceRecentFile: (oldPath, newPath) => {
      writeJsonAtomic(
        paths.recentPath,
        readRecent().map((p) => (p === oldPath ? newPath : p)),
      )
      const renamed = renameStarredItem(readStarred(), oldPath, newPath)
      if (renamed) writeStarredItems(paths.starredPath, renamed)
      hooks.onChanged?.('recent')
    },

    readStarredItems: readStarred,
    readStarredFiles: () => readStarred().map((item) => item.path),
    toggleStarredFile: (filePath) => {
      writeStarredItems(paths.starredPath, toggleStarredItem(readStarred(), filePath))
      hooks.onChanged?.('starred')
    },
    addStarredFiles: (filePaths) => {
      const items = readStarred()
      const next = addStarredItems(items, [...filePaths])
      if (next) writeStarredItems(paths.starredPath, next)
      if (next) hooks.onChanged?.('starred')
      return next ? next.length - items.length : 0
    },
    removeStarredFiles: (filePaths) => {
      const next = dropStarredItems(readStarred(), [...filePaths])
      if (next) {
        writeStarredItems(paths.starredPath, next)
        hooks.onChanged?.('starred')
      }
    },
    setStarredGroup: (filePaths, group) => {
      const next = assignStarredGroup(readStarred(), [...filePaths], group)
      if (next) {
        writeStarredItems(paths.starredPath, next)
        hooks.onChanged?.('starred')
      }
    },
    readStarredGroups: () => starredGroupNames(readStarred()),
    readStarredGroupMap: () => starredGroupMap(readStarred()),
    readExcludedFolders: excluded,
  }
}