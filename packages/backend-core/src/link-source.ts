import { dirname, isAbsolute, posix, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

/** Resolve a local file named by a document link relative to that document. */
export function linkSourcePath(source: string, docPath: string | null): string | null {
  const raw = source.trim()
  if (!raw || isRemoteFile(raw)) return null
  if (/^file:/i.test(raw)) {
    try {
      const url = new URL(raw.replace(/\\/g, '/'))
      url.hostname = ''
      if (process.platform === 'win32' && /^\/(?![a-z]:\/)/i.test(url.pathname)) {
        return decodeURIComponent(url.pathname)
      }
      return fileURLToPath(url)
    } catch {
      return null
    }
  }
  if (/^[a-z][a-z0-9+.-]+:/i.test(raw) && !/^[a-z]:[\\/]/i.test(raw)) return null
  if (isAbsolute(raw) || raw.startsWith('/') || /^[a-z]:[\\/]/i.test(raw)) return raw
  if (!docPath) return null
  if (process.platform === 'win32' && docPath.startsWith('/')) {
    return posix.resolve(posix.dirname(docPath), raw)
  }
  return resolve(dirname(docPath), raw)
}

/** Reject UNC paths and file URLs whose host names a remote machine. */
function isRemoteFile(raw: string): boolean {
  const url = /^file:(.*)$/i.exec(raw.replace(/\\/g, '/'))
  if (!url) return /^[\\/]{2}/.test(raw)
  const slashes = /^\/*/.exec(url[1]!)![0].length
  if (slashes !== 2) return slashes > 3
  const host = url[1]!.slice(2).split('/')[0]
  return host !== '' && host.toLowerCase() !== 'localhost'
}
