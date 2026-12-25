/**
 * Password-protected (ECMA-376 encrypted) docx support. The single integration
 * point for the third-party crypto implementation (officecrypto-tool): if it
 * ever needs replacing, only this module changes.
 *
 * An encrypted docx is not a zip: Word/WPS repackage it as a CFB (OLE2)
 * container holding an EncryptionInfo stream (parameters) and an
 * EncryptedPackage stream (the ciphertext of the real docx zip). Both apps
 * write the same MS-OFFCRYPTO formats (Standard = AES-128/SHA-1, Agile =
 * AES-256/SHA-512), and both open either — so we decrypt both and re-encrypt
 * with Agile, matching Word 2013+ defaults.
 */
import { decryptOoxml as decryptDocx, encryptOoxml as encryptDocx, isEncryptedOoxml as isEncryptedDocx, OoxmlDecryptError as DocxDecryptError, type OoxmlDecryptFailReason as DecryptFailReason } from '@genoffice/electron-utils/ooxml-encryption'

export { decryptDocx, encryptDocx, isEncryptedDocx, DocxDecryptError, type DecryptFailReason }

// ── In-memory password state, keyed per renderer + file path.
// Never persisted: a relaunch re-prompts, exactly like Word/WPS. ──

type RendererId = number | string

function rendererKey(rendererId: RendererId): string {
  return typeof rendererId === 'number' ? 'electron:' + rendererId : rendererId
}

/** Password that can decrypt the bytes currently on disk. */
const diskPasswords = new Map<string, Map<string, string>>()

interface PasswordIntent {
  password: string | null
  revision: number
}

/** Desired password for the next successful save of an existing document. */
const desiredPasswords = new Map<string, Map<string, PasswordIntent>>()
/** Desired password for the next successful save of a pathless document. */
const pendingNewDocPasswords = new Map<string, PasswordIntent>()
let nextIntentRevision = 1

/** paths whose on-disk bytes are currently encrypted (tracked at open/save time:
 *  deterministic, unlike probing the file, which can transiently fail) */
const diskEncryptedPaths = new Map<string, Set<string>>()

function setDiskPassword(key: string, filePath: string, password: string | null): void {
  const forWc = diskPasswords.get(key) ?? new Map<string, string>()
  if (password) forWc.set(filePath, password)
  else forWc.delete(filePath)
  if (forWc.size > 0) diskPasswords.set(key, forWc)
  else diskPasswords.delete(key)
}

/** Record the current on-disk password (null when the opened file is plain). */
export function rememberDocPassword(rendererId: RendererId, filePath: string, password: string | null): void {
  setDiskPassword(rendererKey(rendererId), filePath, password)
}

/** Password for the bytes currently on disk, or null for plain documents. */
export function docPasswordFor(rendererId: RendererId, filePath: string | null | undefined): string | null {
  if (!filePath) return null
  return diskPasswords.get(rendererKey(rendererId))?.get(filePath) ?? null
}

/**
 * Record the user's desired password for the next save. This deliberately does
 * not alter the password for the current on-disk bytes: recovery copies and
 * reopen must keep using that password until a save actually lands.
 */
export function setDocPassword(
  rendererId: RendererId,
  filePath: string | null,
  password: string | null,
): void {
  const key = rendererKey(rendererId)
  const intent = { password, revision: nextIntentRevision++ }
  if (filePath) {
    const forWc = desiredPasswords.get(key) ?? new Map<string, PasswordIntent>()
    forWc.set(filePath, intent)
    desiredPasswords.set(key, forWc)
    return
  }
  pendingNewDocPasswords.set(key, intent)
}

/** Capture a cutoff before document-swap cleanup is queued behind an in-flight save. */
export function currentDocPasswordIntentRevision(): number {
  return nextIntentRevision - 1
}

/**
 * The renderer accepted a different document. Discard only intents that
 * existed at the captured cutoff; a password chosen for the replacement
 * document while cleanup waits behind a save must survive.
 */
export function discardDocPasswordIntents(
  rendererId: RendererId,
  throughRevision = Number.MAX_SAFE_INTEGER,
): void {
  const key = rendererKey(rendererId)
  const forWc = desiredPasswords.get(key)
  if (forWc) {
    for (const [path, intent] of forWc) {
      if (intent.revision <= throughRevision) forWc.delete(path)
    }
    if (forWc.size === 0) desiredPasswords.delete(key)
  }
  const pending = pendingNewDocPasswords.get(key)
  if (pending && pending.revision <= throughRevision) pendingNewDocPasswords.delete(key)
}

export interface DocPasswordSaveSnapshot {
  readonly sourcePath: string | null
  readonly password: string | null
  readonly intentRevision: number | null
}

/**
 * Snapshot the effective desired state before a save starts. A failed write
 * leaves the snapshot uncommitted, while a successful write commits exactly
 * these bytes without consuming a newer intent recorded during the await.
 */
export function snapshotDocPassword(
  rendererId: RendererId,
  filePath: string | null,
): DocPasswordSaveSnapshot {
  const key = rendererKey(rendererId)
  const intent = filePath
    ? desiredPasswords.get(key)?.get(filePath)
    : pendingNewDocPasswords.get(key)
  return {
    sourcePath: filePath,
    password: intent ? intent.password : docPasswordFor(key, filePath),
    intentRevision: intent?.revision ?? null,
  }
}

/**
 * Commit password state only after the atomic file write succeeds. Save As and
 * first-save move a newer concurrent intent to the new path so it remains the
 * desired state for the following save. Returns whether such an intent remains.
 */
export function commitDocPasswordSave(
  rendererId: RendererId,
  snapshot: DocPasswordSaveSnapshot,
  savedPath: string,
): boolean {
  const key = rendererKey(rendererId)
  setDiskPassword(key, savedPath, snapshot.password)
  markDiskEncrypted(key, savedPath, snapshot.password !== null)

  const sourcePath = snapshot.sourcePath
  const forWc = desiredPasswords.get(key) ?? new Map<string, PasswordIntent>()

  if (sourcePath === null) {
    const current = pendingNewDocPasswords.get(key)
    // The target may have stale state from an older document opened in this
    // renderer. Its new baseline is the just-written snapshot.
    forWc.delete(savedPath)
    if (current?.revision === snapshot.intentRevision) {
      pendingNewDocPasswords.delete(key)
    } else if (current) {
      pendingNewDocPasswords.delete(key)
      forWc.set(savedPath, current)
    }
  } else if (sourcePath === savedPath) {
    const current = forWc.get(sourcePath)
    if (current?.revision === snapshot.intentRevision) forWc.delete(sourcePath)
  } else {
    const current = forWc.get(sourcePath)
    forWc.delete(sourcePath)
    forWc.delete(savedPath)
    if (current && current.revision !== snapshot.intentRevision) {
      forWc.set(savedPath, current)
    }
  }

  if (forWc.size > 0) desiredPasswords.set(key, forWc)
  else desiredPasswords.delete(key)
  return forWc.has(savedPath)
}

/**
 * Prepare crash-recovery bytes using only the password for the current disk
 * file. Returning null for an encrypted file with missing state is deliberate:
 * skipping a recovery tick is safer than ever writing its plaintext.
 */
export function prepareRecoveryDocx(
  rendererId: RendererId,
  filePath: string,
  plainBytes: Buffer,
): Buffer | null {
  if (!isDiskEncrypted(rendererId, filePath)) return plainBytes
  const password = docPasswordFor(rendererId, filePath)
  return password ? encryptDocx(plainBytes, password) : null
}

/** Decrypt an encrypted recovery copy with the current disk password. */
export async function decryptRecoveryCopy(
  rendererId: RendererId,
  filePath: string,
  bytes: Buffer,
): Promise<Buffer> {
  if (!isEncryptedDocx(bytes)) return bytes
  const password = docPasswordFor(rendererId, filePath)
  if (!password) {
    throw new DocxDecryptError('unsupported', 'missing password for encrypted recovery copy')
  }
  return decryptDocx(bytes, password)
}

/** File renamed on disk: keep disk and desired state reachable under the new path. */
export function renameDocPassword(rendererId: RendererId, oldPath: string, newPath: string): void {
  const key = rendererKey(rendererId)
  const forWc = diskPasswords.get(key)
  const password = forWc?.get(oldPath)
  if (forWc && password !== undefined) {
    forWc.delete(oldPath)
    forWc.set(newPath, password)
  }
  const desiredForWc = desiredPasswords.get(key)
  const desired = desiredForWc?.get(oldPath)
  if (desiredForWc && desired) {
    desiredForWc.delete(oldPath)
    desiredForWc.set(newPath, desired)
  }
  const encSet = diskEncryptedPaths.get(key)
  if (encSet?.delete(oldPath)) encSet.add(newPath)
}

/**
 * Record whether the file's on-disk bytes are encrypted; called wherever the
 * main process learns the on-disk state (open, and after every save). Recovery
 * copies key off this: they are only encrypted when the on-disk original is,
 * so a post-crash reopen (which can only ever obtain the on-disk file's
 * password) can always decrypt them.
 */
export function markDiskEncrypted(rendererId: RendererId, filePath: string, encrypted: boolean): void {
  const key = rendererKey(rendererId)
  const forWc = diskEncryptedPaths.get(key) ?? new Set<string>()
  if (encrypted) forWc.add(filePath)
  else forWc.delete(filePath)
  diskEncryptedPaths.set(key, forWc)
}

/** The file's on-disk bytes are encrypted (as last opened/saved by this renderer). */
export function isDiskEncrypted(rendererId: RendererId, filePath: string): boolean {
  return diskEncryptedPaths.get(rendererKey(rendererId))?.has(filePath) ?? false
}

/** Renderer torn down (tab closed): its passwords must not outlive it. */
export function forgetDocPasswords(rendererId: RendererId): void {
  const key = rendererKey(rendererId)
  diskPasswords.delete(key)
  desiredPasswords.delete(key)
  pendingNewDocPasswords.delete(key)
  diskEncryptedPaths.delete(key)
}
