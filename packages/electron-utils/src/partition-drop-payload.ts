import {
  KNOWN_UNSUPPORTED_EXTENSIONS,
  OPENABLE_EXTENSIONS,
  extensionPattern,
} from './openable-files'

/** Extensions routed by apps/shell routeDocumentPath. */
export const OPENABLE_DOC_RE = extensionPattern(OPENABLE_EXTENSIONS)

/** Recognized-but-unsupported formats retained for the shell's notice. */
export const KNOWN_UNSUPPORTED_DOC_RE = extensionPattern(KNOWN_UNSUPPORTED_EXTENSIONS)
const MAX_DROPPED_FILES = 20

/** Sanitize and classify paths returned by the desktop drop bridge. */
export function partitionDropPayload(raw: unknown): {
  supported: string[]
  unsupportedExts: string[]
} {
  const supported: string[] = []
  const unsupportedExts: string[] = []
  if (!Array.isArray(raw)) return { supported, unsupportedExts }
  const seen = new Set<string>()
  for (const entry of raw as unknown[]) {
    if (typeof entry !== 'string') continue
    const path = entry.trim()
    if (!path || seen.has(path)) continue
    seen.add(path)
    if (OPENABLE_DOC_RE.test(path)) {
      if (supported.length < MAX_DROPPED_FILES) supported.push(path)
    } else if (KNOWN_UNSUPPORTED_DOC_RE.test(path)) {
      const ext = path.slice(path.lastIndexOf('.') + 1).toLowerCase()
      if (!unsupportedExts.includes(ext)) unsupportedExts.push(ext)
    }
  }
  return { supported, unsupportedExts }
}
