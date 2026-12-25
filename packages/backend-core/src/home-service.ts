import { existsSync, renameSync, statSync } from 'node:fs'
import { createWorkspaceTrash } from './workspace-trash'
import { basename, dirname, join, resolve } from 'node:path'
import { isUnderExcludedFolder } from '@genoffice/electron-utils/excluded-folders'
import { partitionDropPayload } from '@genoffice/electron-utils/partition-drop-payload'
import { DEFAULT_SAVE_DIR_KEY, isUsableSaveDir } from '@genoffice/electron-utils/default-save-dir'
import { GITHUB_REPO_URL } from '@genoffice/electron-utils/github-menu'
import {
  HOME_CHANNELS,
  ApiError,
  type ApiContext,
  type EditorKind,
  type NewFileOpts,
  type FolderListing,
  type FolderRoot,
  type MoveConflictPolicy,
  type MoveResult,
  type RecentEntry,
  type RecentPage,
  type RenameResult,
  type StarPromptShow,
} from '@genoffice/api-contract'
import { readAppSettings, writeAppSetting } from './settings'
import type { LibraryStore } from './library'
import {
  FOLDER_ROOTS_KEY,
  describeExtraRoot,
  readExtraRoots,
  withExtraRoot,
  withoutExtraRoot,
} from './folder-roots'
import {
  createFolder,
  describeRoot,
  FolderWatcher,
  isInsideRoot,
  listFolder as listFolderContents,
  movePathsInto,
  pathsUnder,
  rebasePath,
  renameFolder,
  type FolderErrors,
} from './folder-tree'
import { isSameFile, isValidRawRenameName } from './rename-validation'
import { isMoveSource, isUserVisibleFile, type FileTargetSources } from './file-targets'
import { appForPath, OPENABLE_EXTENSIONS, parseOpenPage, renameStaysInApp } from './app-routing'
import {
  capStatPaths,
  matchesExtFamily,
  normalizeRecentQuery,
  pageRecentPaths,
  statPathEntriesAsync,
} from './recent-files'
import { duplicateDocumentFile } from './tab-duplicate'
import {
  clearCloudProjectsStore,
  cloudProjectExternalUrl,
  GENSPARK_ORIGIN,
  readCloudProjectsStore,
  syncCloudProjects,
} from './cloud-projects'
import {
  STAR_PROMPT_KEY,
  asStarPromptState,
  shouldShowStarPrompt,
  shouldShowUpgradeStarPrompt,
  withDocOpen,
  withFirstRun,
  withResolved,
  withShown,
  type StarPromptState,
} from './star-prompt'
import { homeCliContext, runHomeCli, type HomeCliDeps } from './home-cli'
import type { CliRunner } from './mcp/cli-runner'
import type { BackendCore } from './core'

export interface HomeLabels {
  errBadArgs: string
  errBadName: string
  errBadExtension: string
  errMissing: string
  errExists: string
  errRenameFailed: string
  errDuplicateFailed: string
  copySuffix: string
  addFolderTitle: string
  saveFolderTitle: string
  folderUnusable: string
  saveFolderUnusable: string
}

const DEFAULT_LABELS: HomeLabels = {
  errBadArgs: 'Invalid arguments',
  errBadName: 'Invalid name',
  errBadExtension: 'That extension does not belong to this app',
  errMissing: 'File not found',
  errExists: 'A file with that name already exists',
  errRenameFailed: 'Rename failed',
  errDuplicateFailed: 'Duplicate failed',
  copySuffix: 'copy',
  addFolderTitle: 'Add folder',
  saveFolderTitle: 'Choose save folder',
  folderUnusable: 'The folder cannot be read',
  saveFolderUnusable: 'The save folder cannot be used',
}

export interface HomeServiceHooks {
  onFoldersChanged?: (directories: string[]) => void
  refreshFileIndex?: () => void
  onFileMoved?: (oldPath: string, newPath: string) => void
  /** paths tracked by the shell outside the library (projects, slides recents, open tabs) */
  trackedPaths?: () => readonly string[]
  /** non-folder paths dropped onto the home tree (files) */
  onDroppedFiles?: (paths: string[]) => void
  trashItem?: (path: string) => Promise<void>
  openTrash?: () => Promise<boolean>
  fileDialogError?: (title: string, error: unknown) => void
  /** dev-only star prompt preview */
  forceStarPrompt?: () => boolean
}

export interface HomeServiceDeps {
  library: LibraryStore
  appVersion?: string
  paths: {
    userDataDir: string
    settingsPath: string
    defaultSaveDir: () => string
  }
  labels?: (() => Partial<HomeLabels>) | Partial<HomeLabels>
  hooks?: HomeServiceHooks
  /** bundled CLI runner for the Ask AI home commands */
  cliRunner?: () => CliRunner
  /** override the scratch root (default: <userData>/ask-ai-work) */
  cliWorkRoot?: () => string
}

export interface HomeService {
  syncFolderWatchers(): void
  close(): void
  recents(query: unknown): Promise<RecentPage>
  starred(query: unknown): Promise<RecentPage>
  addFolderRoot(path: string): FolderRoot | null
  cloudStorePath(): string
  clearCloudStore(): void
  starPrompt: {
    read(): StarPromptState
    write(state: StarPromptState): void
    stampFirstRun(now: number): void
    recordDocOpen(): void
    setUpgradePending(pending: boolean): void
    shouldShow(): StarPromptShow
    action(action: unknown): void
  }
}

function stringPaths(value: unknown): string[] {
  return Array.isArray(value) ? value.filter((p): p is string => typeof p === 'string') : []
}

function statMaybeFile(path: string): { isFile: () => boolean } | null {
  try {
    return statSync(path)
  } catch {
    return null
  }
}

function tuple(raw: unknown, count: number): unknown[] {
  return Array.isArray(raw) ? raw : count === 1 ? [raw] : [raw, undefined, undefined]
}

export function registerHomeService(core: BackendCore, deps: HomeServiceDeps): HomeService {
  const { library, paths, hooks = {} } = deps
  core.register(HOME_CHANNELS.getAppVersion, () => deps.appVersion ?? '0.0.0')
  const resolveLabels = (): HomeLabels => ({
    ...DEFAULT_LABELS,
    ...(typeof deps.labels === 'function' ? deps.labels() : deps.labels),
  })
  // resolved lazily so localized labels call the shell's current language at use time
  const labels = new Proxy({} as HomeLabels, {
    get: (_target, prop) => resolveLabels()[prop as keyof HomeLabels],
  })
  const settingsPath = paths.settingsPath
  const defaultSaveDir = paths.defaultSaveDir
  const cloudStorePath = (): string => join(paths.userDataDir, 'cloud-projects.json')

  const extraFolderRoots = (): string[] =>
    readExtraRoots(readAppSettings(settingsPath), defaultSaveDir())
  const folderRootPaths = (): string[] => [defaultSaveDir(), ...extraFolderRoots()]
  const watchers = new Map<string, FolderWatcher>()
  let closed = false
  function syncFolderWatchers(): void {
    if (!hooks.onFoldersChanged || closed) return
    const excluded = library.readExcludedFolders()
    const wanted = new Set(folderRootPaths().filter(
      root => existsSync(root) && !isUnderExcludedFolder(root, excluded),
    ))
    for (const [root, watcher] of watchers) {
      if (wanted.has(root) && watcher.active) continue
      watcher.close()
      watchers.delete(root)
    }
    for (const root of wanted) {
      if (watchers.has(root)) continue
      watchers.set(root, new FolderWatcher(root, (dirs) => {
        hooks.refreshFileIndex?.()
        hooks.onFoldersChanged?.(dirs)
      }))
    }
  }
  const insideAnyRoot = (path: string): boolean =>
    folderRootPaths().some((root) => isInsideRoot(root, path))
  core.paths.setFolderPolicy((dir) => {
    try {
      return insideAnyRoot(dir) && statSync(dir).isDirectory()
    } catch {
      return false
    }
  })
  const isAnyRoot = (path: string): boolean => {
    const key = resolve(path)
    return folderRootPaths().some((root) => resolve(root) === key)
  }
  const insideRoot = (path: unknown): path is string =>
    typeof path === 'string' && insideAnyRoot(path)

  const folderErrors = (): FolderErrors => ({
    badArgs: labels.errBadArgs,
    badName: labels.errBadName,
    missing: labels.errMissing,
    exists: labels.errExists,
    failed: labels.errRenameFailed,
  })

  const trackedPaths = (): string[] => [
    ...library.readRecentFiles(),
    ...library.readStarredFiles(),
    ...(hooks.trackedPaths?.() ?? []),
  ]
  const fileTargetSources = (): FileTargetSources => ({
    insideAnyRoot: (p) => insideAnyRoot(p),
    trackedPaths: trackedPaths(),
  })
  const trackedFilesUnder = (dir: string): string[] => pathsUnder(dir, [...trackedPaths(),...core.paths.tracked()])

  const afterFileMoved = async (oldPath: string, newPath: string): Promise<void> => {
    library.replaceRecentFile(oldPath, newPath)
    hooks.onFileMoved?.(oldPath, newPath)
    await core.paths.moved(oldPath,newPath)
  }
  const afterFolderMoved = async (
    oldDir: string,
    newDir: string,
    filesBefore: readonly string[],
  ): Promise<void> => {
    await Promise.all(filesBefore.map(file=>afterFileMoved(file,rebasePath(file,oldDir,newDir))))
  }

  const workspaceTrash = createWorkspaceTrash(paths.userDataDir, folderRootPaths)
  const trash = (path: string, original?: string) =>
    hooks.trashItem ? hooks.trashItem(path) : workspaceTrash.put(path, original)

  const statEntries = (pathsToStat: string[]): Promise<RecentEntry[]> =>
    statPathEntriesAsync(pathsToStat, new Set(library.readStarredFiles()))

  // ---- star prompt ----
  const readStarPrompt = (): StarPromptState =>
    asStarPromptState(readAppSettings(settingsPath)[STAR_PROMPT_KEY])
  const writeStarPrompt = (state: StarPromptState): void => {
    writeAppSetting(settingsPath, STAR_PROMPT_KEY, state)
  }
  let upgradeStarPromptPending = false
  let starPromptSessionGrant: StarPromptShow | null = null
  const starPrompt: HomeService['starPrompt'] = {
    read: readStarPrompt,
    write: writeStarPrompt,
    stampFirstRun: (now) => {
      try {
        const state = readStarPrompt()
        const stamped = withFirstRun(state, now)
        if (stamped !== state) writeStarPrompt(stamped)
      } catch {
        // settings write failures must never block startup
      }
    },
    recordDocOpen: () => {
      try {
        const state = readStarPrompt()
        const next = withDocOpen(state)
        if (next !== state) writeStarPrompt(next)
      } catch {
        // settings write failures must never break opening a document
      }
    },
    setUpgradePending: (pending) => {
      upgradeStarPromptPending = pending
    },
    shouldShow: () => {
      if (starPromptSessionGrant) return starPromptSessionGrant
      const now = Date.now()
      const state = readStarPrompt()
      const docOpens = state.docOpens ?? 0
      if (hooks.forceStarPrompt?.()) return { show: true, docOpens }
      const grant = (): StarPromptShow => {
        writeStarPrompt(withShown(state, now))
        starPromptSessionGrant = { show: true, docOpens }
        return starPromptSessionGrant
      }
      if (upgradeStarPromptPending) {
        upgradeStarPromptPending = false
        if (shouldShowUpgradeStarPrompt(state)) return grant()
      }
      if (!shouldShowStarPrompt(state, now)) return { show: false, docOpens }
      return grant()
    },
    action: (action) => {
      if (action !== 'starred' && action !== 'later') return
      starPromptSessionGrant = null
      if (action === 'starred') writeStarPrompt(withResolved(readStarPrompt()))
    },
  }

  // ---- home CLI ----
  const homeCliDeps = (): HomeCliDeps | null => {
    if (!deps.cliRunner) return null
    return {
      runner: deps.cliRunner,
      workRoot: deps.cliWorkRoot ?? (() => join(paths.userDataDir, 'ask-ai-work')),
      outDir: defaultSaveDir,
      sourcePaths: library.readStarredFiles,
      recordRecent: library.recordRecentFile,
    }
  }

  const addFolderRoot = (path: string): FolderRoot | null => {
    const extras = withExtraRoot(extraFolderRoots(), defaultSaveDir(), path)
    if (!extras) return null
    writeAppSetting(settingsPath, FOLDER_ROOTS_KEY, extras)
    syncFolderWatchers()
    hooks.refreshFileIndex?.()
    return describeExtraRoot(path)
  }

  const duplicateFile = async (path: string): Promise<void> => {
    await duplicateDocumentFile(path, {
      copySuffix: labels.copySuffix,
      recordRecentFile: library.recordRecentFile,
      onError: (error) => hooks.fileDialogError?.(labels.errDuplicateFailed, error),
    })
  }

  // ---- method registration ----

  core.register(HOME_CHANNELS.recents, (query) =>
    pageRecentPaths(library.readRecentFiles(), query, new Set(library.readStarredFiles())),
  )

  function validateOpenPath(raw: unknown, ctx: ApiContext, picked = false): 'ok' | 'missing' | 'refused' {
    if (typeof raw !== 'string' || !raw || raw.length > 4096) return 'refused'
    if (!existsSync(raw)) return 'missing'
    return picked || isUserVisibleFile(raw, fileTargetSources()) || ctx.editor?.canOpen?.(raw)
      ? 'ok' : 'refused'
  }
  core.register(HOME_CHANNELS.validateOpenPath, validateOpenPath)

  async function openPath(ctx: ApiContext, path: unknown, opts?: unknown, picked = false): Promise<'missing' | 'refused' | void> {
    const result = validateOpenPath(path, ctx, picked)
    if (result !== 'ok') return result
    if (typeof path !== 'string' || !statMaybeFile(path)?.isFile()) return 'refused'
    const kind = appForPath(path)
    if (!kind || !ctx.editor || ctx.signal?.aborted) return 'refused'
    const page = kind === 'pdf' ? parseOpenPage(opts) : undefined
    if (!(await ctx.editor.open({ kind, path, ...(page ? { page } : {}) }))) {
      return existsSync(path) ? 'refused' : 'missing'
    }
    hooks.refreshFileIndex?.()
  }
  core.register(HOME_CHANNELS.openPath, (raw, ctx) => {
    const [path, opts] = tuple(raw, 2)
    return openPath(ctx, path, opts)
  })
  core.register(HOME_CHANNELS.browse, async (_, ctx) => {
    if (!ctx.editor) throw new ApiError('not-implemented', 'Opening an editor requires a view')
    let selected: readonly string[]
    if (ctx.editor.pickFiles) selected = await ctx.editor.pickFiles()
    else {
      const result = await ctx.dialog?.showOpenDialog({
        title: 'Open', filters: [{ name: 'Supported files', extensions: [...OPENABLE_EXTENSIONS] }],
        properties: ['openFile', 'multiSelections'],
      })
      if (!result || result.canceled) return
      selected = result.filePaths
    }
    for (const path of selected) await openPath(ctx, path, undefined, true)
  })
  const openBlank = (kind: EditorKind) => async (options: NewFileOpts | void, ctx: ApiContext) => {
    if (!ctx.editor) throw new ApiError('not-implemented', 'Opening an editor requires a view')
    const dir = options?.dir
    const newFile = typeof dir === 'string' && dir && dir.length <= 4096 ? { dir } : {}
    if (!ctx.signal?.aborted) await ctx.editor.open({ kind, newFile })
  }
  core.register(HOME_CHANNELS.newDoc, openBlank('docs'))
  core.register(HOME_CHANNELS.newSheet, openBlank('sheets'))
  core.register(HOME_CHANNELS.newSlide, openBlank('slides'))
  core.register(HOME_CHANNELS.newMarkdown, openBlank('markdown'))
  core.register(HOME_CHANNELS.newHtml, openBlank('html'))
  core.register(HOME_CHANNELS.newWhiteboard, openBlank('whiteboard'))
  core.register(HOME_CHANNELS.newPdf, openBlank('pdf'))

  core.register(HOME_CHANNELS.starred, async (query) => {
    const { offset, limit, ext } = normalizeRecentQuery(query)
    const raw = (query && typeof query === 'object' ? query : {}) as { group?: unknown }
    const group = typeof raw.group === 'string' && raw.group ? raw.group : undefined
    const groupOf = library.readStarredGroupMap()
    const list = library.readStarredFiles()
    const scoped = group ? list.filter((p) => groupOf.get(p) === group) : list
    const all = (await statEntries(scoped))
      .sort((a, b) => b.mtimeMs - a.mtimeMs)
      .map((entry) => {
        const g = groupOf.get(entry.path)
        return g ? { ...entry, group: g } : entry
      })
    const filtered = ext ? all.filter((entry) => matchesExtFamily(entry.ext, ext)) : all
    return {
      entries: limit === 0 ? [] : filtered.slice(offset, offset + limit),
      total: filtered.length,
      totalAll: all.length,
    }
  })

  core.register(HOME_CHANNELS.starredGroups, () => library.readStarredGroups())

  core.register(HOME_CHANNELS.setStarredGroup, (raw) => {
    const [pathsRaw, group] = tuple(raw, 2)
    library.setStarredGroup(
      stringPaths(pathsRaw),
      typeof group === 'string' && group ? group : null,
    )
  })

  core.register(HOME_CHANNELS.statPaths, (raw) => statEntries(capStatPaths(stringPaths(raw))))

  core.register(HOME_CHANNELS.toggleStar, (path) => {
    if (typeof path === 'string') library.toggleStarredFile(path)
  })

  core.register(HOME_CHANNELS.unstarPaths, (raw) => {
    library.removeStarredFiles(stringPaths(raw))
  })

  core.register(HOME_CHANNELS.starFolderFiles, (dir) => {
    if (!insideRoot(dir)) return 0
    return library.addStarredFiles(
      listFolderContents(dir, new Set()).files.map((file) => file.path),
    )
  })

  core.register(HOME_CHANNELS.removeRecent, (raw) => {
    const list = stringPaths(raw)
    library.removeRecentFiles(list)
    library.removeStarredFiles(list.filter((p) => !existsSync(p)))
  })

  core.register(HOME_CHANNELS.renameFile, async (raw): Promise<RenameResult> => {
    const [path, newName] = tuple(raw, 2) as [unknown, unknown]
    if (typeof path !== 'string' || typeof newName !== 'string') {
      return { ok: false, error: labels.errBadArgs }
    }
    if (!isValidRawRenameName(newName)) return { ok: false, error: labels.errBadName }
    if (!renameStaysInApp(path, newName.trim())) return { ok: false, error: labels.errBadExtension }
    if (!isUserVisibleFile(path, fileTargetSources())) {
      return { ok: false, error: labels.errBadArgs }
    }
    const name = newName.trim()
    if (!existsSync(path)) return { ok: false, error: labels.errMissing }
    const target = join(dirname(path), name)
    if (target === path) return { ok: true, path }
    if (existsSync(target) && !isSameFile(path, target)) {
      return { ok: false, error: labels.errExists }
    }
    try {
      renameSync(path, target)
    } catch (err) {
      return {
        ok: false,
        error: err instanceof Error ? err.message : labels.errRenameFailed,
      }
    }
    await afterFileMoved(path, target)
    return { ok: true, path: target }
  })

  core.register(HOME_CHANNELS.duplicateFile, async (path) => {
    if (typeof path !== 'string' || !existsSync(path)) return
    if (!isUserVisibleFile(path, fileTargetSources())) return
    await duplicateFile(path)
  })

  core.register(HOME_CHANNELS.deleteFiles, async (raw) => {
    const targets = fileTargetSources()
    const list = stringPaths(raw).filter(
      (p) => isUserVisibleFile(p, targets) && statMaybeFile(p)?.isFile() !== false,
    )
    const removed: string[] = []
    for (const path of new Set(list)) {
      try {
        await trash(path)
        removed.push(path)
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'ENOENT' && !existsSync(path)) removed.push(path)
        else hooks.fileDialogError?.('Could not move to trash', error)
      }
    }
    library.removeRecentFiles(removed)
    library.removeStarredFiles(removed)
  })

  core.register(HOME_CHANNELS.openTrash, async (_, ctx) => {
    if (hooks.openTrash) await hooks.openTrash()
    else if (ctx.dialog) await workspaceTrash.open(ctx.dialog)
  })

  core.register(HOME_CHANNELS.folderRoots, (): FolderRoot[] => {
    const roots = [describeRoot(defaultSaveDir()), ...extraFolderRoots().map(describeExtraRoot)]
    syncFolderWatchers()
    return roots
  })

  core.register(HOME_CHANNELS.pickExcludedFolder, async (_params, context) => {
    const result = await context.dialog?.showOpenDialog({
      properties: ['openDirectory', 'createDirectory'],
    })
    return !result || result.canceled ? null : (result.filePaths[0] ?? null)
  })

  core.register(HOME_CHANNELS.addFolderRoot, async (_params, context) => {
    const result = await context.dialog?.showOpenDialog({
      title: labels.addFolderTitle,
      properties: ['openDirectory'],
    })
    const picked = result?.filePaths[0]
    if (!result || result.canceled || !picked) return null
    if (!describeExtraRoot(picked).readable) {
      await context.dialog?.showMessageBox({
        type: 'error',
        message: labels.folderUnusable,
        detail: picked,
      })
      return null
    }
    return addFolderRoot(picked)
  })

  core.register(HOME_CHANNELS.pickDefaultSaveDir, async (_params, context) => {
    const result = await context.dialog?.showOpenDialog({
      title: labels.saveFolderTitle,
      defaultPath: defaultSaveDir(),
      properties: ['openDirectory', 'createDirectory'],
    })
    const picked = result?.filePaths[0]
    if (!result || result.canceled || !picked) return null
    if (!isUsableSaveDir(picked)) {
      await context.dialog?.showMessageBox({
        type: 'error',
        message: labels.saveFolderUnusable,
        detail: picked,
      })
      return null
    }
    writeAppSetting(settingsPath, DEFAULT_SAVE_DIR_KEY, picked)
    syncFolderWatchers()
    hooks.refreshFileIndex?.()
    return picked
  })

  core.register(HOME_CHANNELS.dropFolderRoots, async (raw, context): Promise<FolderRoot[]> => {
    const added: FolderRoot[] = []
    const files: string[] = []
    for (const path of stringPaths(raw)) {
      if (!describeExtraRoot(path).readable) {
        files.push(path)
        continue
      }
      const root = addFolderRoot(path)
      if (root) added.push(root)
    }
    if (files.length > 0) {
      if (context.transport === 'electron' && hooks.onDroppedFiles) {
        hooks.onDroppedFiles(files)
      } else {
        const { supported, unsupportedExts } = partitionDropPayload(files)
        for (const path of supported) await context.openFile?.(path)
        if (unsupportedExts.length) {
          await context.dialog?.showMessageBox({
            type: 'warning',
            message: 'Unsupported file formats: ' + unsupportedExts.join(', '),
          })
        }
      }
    }
    return added
  })

  core.register(HOME_CHANNELS.removeFolderRoot, (path) => {
    if (typeof path !== 'string') return
    const extras = withoutExtraRoot(extraFolderRoots(), path)
    writeAppSetting(settingsPath, FOLDER_ROOTS_KEY, extras)
    syncFolderWatchers()
    hooks.refreshFileIndex?.()
  })

  core.register(HOME_CHANNELS.listFolder, (dir): FolderListing => {
    if (!insideRoot(dir)) return { dir: String(dir), folders: [], files: [] }
    return listFolderContents(dir, new Set(library.readStarredFiles()))
  })

  core.register(HOME_CHANNELS.createFolder, (raw): RenameResult => {
    const [parent, name] = tuple(raw, 2)
    if (!insideRoot(parent) || typeof name !== 'string') {
      return { ok: false, error: labels.errBadArgs }
    }
    return createFolder(parent, name, folderErrors())
  })

  core.register(HOME_CHANNELS.renameFolder, async (raw): Promise<RenameResult> => {
    const [dir, newName] = tuple(raw, 2)
    if (!insideRoot(dir) || isAnyRoot(dir) || typeof newName !== 'string') {
      return { ok: false, error: labels.errBadArgs }
    }
    const filesBefore = trackedFilesUnder(dir)
    const result = renameFolder(dir, newName, folderErrors())
    if (result.ok && result.path && result.path !== dir) {
      await afterFolderMoved(dir, result.path, filesBefore)
    }
    return result
  })

  core.register(HOME_CHANNELS.movePaths, async (raw): Promise<MoveResult> => {
    const [pathsRaw, targetDir, policy] = tuple(raw, 3)
    const list = stringPaths(pathsRaw)
    if (!insideRoot(targetDir)) {
      const error = labels.errBadArgs
      return { moved: [], conflicts: [], failed: list.map((path) => ({ path, error })) }
    }
    const conflictPolicy: MoveConflictPolicy =
      policy === 'replace' || policy === 'keepBoth' || policy === 'skip' ? policy : 'ask'
    const isDir = (p: string): boolean => {
      try {
        return statSync(p).isDirectory()
      } catch {
        return false
      }
    }
    const moveSources = {
      ...fileTargetSources(),
      isDirectory: isDir,
      isAnyRoot,
    }
    const sources = list.filter((p) => isMoveSource(p, moveSources))
    const dirFiles = new Map(sources.filter(isDir).map((p) => [p, trackedFilesUnder(p)]))
    const displaced = new Map<string, string>()
    const replaced:Promise<void>[]=[]
    const result = movePathsInto(sources, targetDir, conflictPolicy, folderErrors(), {
      replaceExisting: (path) => {
        const parked = join(dirname(path), `.genoffice-replaced-${Date.now()}-${basename(path)}`)
        const files = isDir(path) ? trackedFilesUnder(path) : [path]
        renameSync(path, parked)
        return {
          commit: () => {
            displaced.set(parked, path)
            library.removeRecentFiles(files)
            library.removeStarredFiles(files)
            for (const file of files) {
              hooks.onFileMoved?.(file, rebasePath(file, path, parked))
              replaced.push(core.paths.moved(file,rebasePath(file,path,parked)))
            }
          },
          rollback: () => renameSync(parked, path),
        }
      },
    })
    await Promise.all(replaced)
    for (const [parked, original] of displaced) {
      try {
        await trash(parked, original)
      } catch (error) {
        // The replacement is already committed; keep the displaced copy recoverable.
        hooks.fileDialogError?.('Previous version retained at ' + parked, error)
      }
    }
    for (const { from, to } of result.moved) {
      const files = dirFiles.get(from)
      if (files) await afterFolderMoved(from, to, files)
      else await afterFileMoved(from, to)
    }
    return result
  })

  core.register(HOME_CHANNELS.deleteFolder, async (dir) => {
    if (!insideRoot(dir) || isAnyRoot(dir)) return
    const files = trackedFilesUnder(dir)
    try {
      await trash(dir)
    } catch (error) {
      hooks.fileDialogError?.('Could not move to trash', error)
      return
    }
    library.removeRecentFiles(files)
    library.removeStarredFiles(files)
  })

  core.register(HOME_CHANNELS.starPromptShouldShow, () => starPrompt.shouldShow())
  core.register(HOME_CHANNELS.starPromptAction, (action) => starPrompt.action(action))

  core.register(HOME_CHANNELS.openGenTeam, (_, ctx) => ctx.openExternal?.('https://genoffice.ai/join'))
  core.register(HOME_CHANNELS.openCreditUsage, (_, ctx) => ctx.openExternal?.(GENSPARK_ORIGIN + '/credit-usage'))
  core.register(HOME_CHANNELS.openGitHubRepo, (_, ctx) => ctx.openExternal?.(GITHUB_REPO_URL))
  core.register(HOME_CHANNELS.openCloudProject, (project, ctx) => {
    const url = cloudProjectExternalUrl(project)
    if (url) return ctx.openExternal?.(url)
  })
  core.register(HOME_CHANNELS.cloudProjectsCached, () => readCloudProjectsStore(cloudStorePath()))
  core.register(HOME_CHANNELS.cloudProjects, () => syncCloudProjects(cloudStorePath()))

  if (homeCliDeps()) {
    core.register('kb:cli-context', (sessionId) =>
      homeCliContext(homeCliDeps()!, typeof sessionId === 'string' ? sessionId : ''),
    )
    core.register('kb:run-cli', async (raw) => {
      const req = (raw && typeof raw === 'object' ? raw : {}) as {
        sessionId?: unknown
        args?: unknown
        files?: unknown
        sources?: unknown
      }
      return runHomeCli(homeCliDeps()!, typeof req.sessionId === 'string' ? req.sessionId : '', {
        args: Array.isArray(req.args) ? (req.args as string[]) : [],
        files: Array.isArray(req.files) ? (req.files as { name: string; content: string }[]) : [],
        sources: Array.isArray(req.sources) ? (req.sources as string[]) : [],
      })
    })
  }

  return {
    recents: (query) =>
      pageRecentPaths(library.readRecentFiles(), query, new Set(library.readStarredFiles())),
    starred: async (query) => {
      const { offset, limit, ext } = normalizeRecentQuery(query)
      const raw = (query && typeof query === 'object' ? query : {}) as { group?: unknown }
      const group = typeof raw.group === 'string' && raw.group ? raw.group : undefined
      const groupOf = library.readStarredGroupMap()
      const list = library.readStarredFiles()
      const scoped = group ? list.filter((p) => groupOf.get(p) === group) : list
      const all = (await statEntries(scoped))
        .sort((a, b) => b.mtimeMs - a.mtimeMs)
        .map((entry) => {
          const g = groupOf.get(entry.path)
          return g ? { ...entry, group: g } : entry
        })
      const filtered = ext ? all.filter((entry) => matchesExtFamily(entry.ext, ext)) : all
      return {
        entries: limit === 0 ? [] : filtered.slice(offset, offset + limit),
        total: filtered.length,
        totalAll: all.length,
      }
    },
    syncFolderWatchers,
    close() {
      closed = true
      for (const watcher of watchers.values()) watcher.close()
      watchers.clear()
    },
    addFolderRoot,
    cloudStorePath,
    clearCloudStore: () => clearCloudProjectsStore(cloudStorePath()),
    starPrompt,
  }
}
