import { realpath, stat } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'

async function canonicalPath(path: string): Promise<string> {
  const absolute = resolve(path)
  try {
    return await realpath(absolute)
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
    return join(await realpath(dirname(absolute)), basename(absolute))
  }
}

/** Preserve the original document when a selected copy aliases its path. */
export async function isSamePdfFile(source: string, target: string): Promise<boolean> {
  const [sourcePath, targetPath] = await Promise.all([canonicalPath(source), canonicalPath(target)])
  if (sourcePath === targetPath) return true
  try {
    const [sourceInfo, targetInfo] = await Promise.all([stat(source), stat(target)])
    return sourceInfo.dev === targetInfo.dev && sourceInfo.ino === targetInfo.ino
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
    return false
  }
}
