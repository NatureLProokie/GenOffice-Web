/** Resolves local action targets and preserves the file-opening policy across hosts. */
import { extname, isAbsolute, resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

export function actionFilePath(target: string, deckPath: string | null): string | null {
  const text = target.trim()
  if (!text) return null
  if (/^file:/i.test(text)) {
    try {
      const url = new URL(text)
      if (url.hostname && url.hostname !== 'localhost') return null
      url.hostname = ''
      return fileURLToPath(url)
    } catch {
      return null
    }
  }
  if (/^[a-z][a-z0-9+.-]+:/i.test(text) || text.startsWith('\\\\')) return null
  let path = text
  try {
    path = decodeURIComponent(text)
  } catch {
    // A literal percent sign is valid in a local file name.
  }
  if (isAbsolute(path)) return path
  return deckPath ? resolve(dirname(deckPath), path) : null
}

const PROGRAMS = new Set(
  (
    'app command tool sh bash zsh csh ksh fish terminal workflow action scpt scptd applescript osax ' +
    'pkg mpkg dmg jar py pyc rb pl php exe com bat cmd msi msp scr pif ps1 psm1 vb vbs vbe js jse ' +
    'wsf wsh hta cpl reg inf lnk url webloc inetloc fileloc desktop appimage run bin deb rpm'
  ).split(' '),
)

export const opensAsProgram = (path: string): boolean =>
  PROGRAMS.has(extname(path).slice(1).toLowerCase())
