import { linkSync, readFileSync, statSync, unlinkSync, writeFileSync } from 'node:fs'
import { basename, dirname, join } from 'node:path'
import { copyFileExclusiveSync } from '@genoffice/electron-utils/copy-file'

/** Sanitize a proposed base name into a safe filename: strip illegal path chars, collapse whitespace, cap length; null if nothing survives. (Mirrors docs' deriveAutoFileName.) */
function sanitizeAutoRenameBase(raw: string): string | null {
  const cleaned = raw
    // eslint-disable-next-line no-control-regex -- stripping control chars is the point here
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^\.+|\.+$/g, '')
    .trim()
  if (!cleaned) return null
  // Windows device names stay reserved with an extension (CON.pdf is still
  // CON): suffix them so the no-clobber move works there instead of failing.
  const safe = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i.test(cleaned) ? cleaned + '_' : cleaned
  return safe.length > 40 ? safe.slice(0, 40).trim() : safe
}

export type NoClobberMoveResult = 'moved' | 'occupied' | 'failed'

export interface NoClobberFileOps {
  link(source: string, target: string): void
  copyExclusive(source: string, target: string): void
  unlink(path: string): void
  identity(path: string): string
  readSource(path: string): Buffer
  matchesSource(path: string, bytes: Buffer): boolean
  restoreSource(path: string, bytes: Buffer): void
}

const defaultNoClobberFileOps: NoClobberFileOps = {
  link: linkSync,
  copyExclusive: copyFileExclusiveSync,
  unlink: unlinkSync,
  identity: (path) => {
    const stats = statSync(path, { bigint: true })
    return `${stats.dev}:${stats.ino}`
  },
  readSource: (path) => readFileSync(path),
  matchesSource: (path, bytes) => readFileSync(path).equals(bytes),
  restoreSource: (path, bytes) => writeFileSync(path, bytes, { flag: 'wx', flush: true }),
}

function fileErrorCode(error: unknown): string | undefined {
  return error && typeof error === 'object' && 'code' in error
    ? String((error as NodeJS.ErrnoException).code)
    : undefined
}

const LINK_COPY_FALLBACK_CODES = new Set(['ENOSYS', 'ENOTSUP', 'EOPNOTSUPP', 'EPERM', 'EXDEV'])

/**
 * Same-directory no-clobber move. A hard link reserves the exact destination
 * atomically and without copying PDF bytes; filesystems without hard-link
 * support fall back to an exclusive copy. Removing the old directory entry
 * completes the move. If that final unlink fails, the reserved destination is
 * removed only while it is still the exact entry we created.
 */
export function movePdfFileNoClobber(
  source: string,
  target: string,
  overrides: Partial<NoClobberFileOps> = {},
): NoClobberMoveResult {
  const ops = { ...defaultNoClobberFileOps, ...overrides }
  let sourceBytes: Buffer
  try {
    sourceBytes = ops.readSource(source)
  } catch {
    return 'failed'
  }
  try {
    ops.link(source, target)
  } catch (linkError) {
    const code = fileErrorCode(linkError)
    if (code === 'EEXIST') return 'occupied'
    if (!code || !LINK_COPY_FALLBACK_CODES.has(code)) return 'failed'
    try {
      ops.copyExclusive(source, target)
    } catch (copyError) {
      return fileErrorCode(copyError) === 'EEXIST' ? 'occupied' : 'failed'
    }
  }

  let createdIdentity: string
  try {
    createdIdentity = ops.identity(target)
  } catch {
    // The source is still intact. Do not remove a target that no longer
    // proves to be the entry this operation created.
    return 'failed'
  }

  try {
    ops.unlink(source)
  } catch {
    try {
      if (ops.identity(target) === createdIdentity && ops.matchesSource(target, sourceBytes)) {
        ops.unlink(target)
      }
    } catch {
      // Preserve an entry that no longer proves to be ours.
    }
    return 'failed'
  }

  try {
    if (ops.identity(target) === createdIdentity && ops.matchesSource(target, sourceBytes)) {
      return 'moved'
    }
  } catch {
    // Restore below from the in-memory source snapshot.
  }

  // A concurrent actor replaced or removed target between reservation and
  // source unlink. Recreate the original source path before reporting failure.
  try {
    ops.restoreSource(source, sourceBytes)
  } catch {
    // Best effort: an actor with write access to the directory may also have
    // raced the source path. Never claim success or grant the suspect target.
  }
  return 'failed'
}


export function autoRenamePdfFile(path: string, proposed: string): { renamed: false } | { renamed: true; path: string; name: string } {
  const base = sanitizeAutoRenameBase(proposed)
  if (!base) return { renamed: false }
  for (let suffix = 1; suffix <= 10_000; suffix++) {
    const target = join(dirname(path), suffix === 1 ? base + '.pdf' : base + '-' + suffix + '.pdf')
    if (target === path) return { renamed: false }
    const result = movePdfFileNoClobber(path, target)
    if (result === 'moved') return { renamed: true, path: target, name: basename(target) }
    if (result === 'failed') return { renamed: false }
  }
  return { renamed: false }
}
