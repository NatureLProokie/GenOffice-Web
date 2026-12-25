/** Image attachment extensions are sent to the model as multimodal input. */
export const ATTACHMENT_IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])

export interface AttachmentMeta {
  /** Absolute path on the backend host. File contents are read only on demand. */
  path: string
  name: string
  /** Lowercase extension without the dot. */
  ext: string
  sizeBytes: number
}

export interface AttachmentAddResult {
  accepted: AttachmentMeta[]
  /** Per-file rejection messages such as unsupported type or unreadable file. */
  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
  name?: string
  totalChars?: number
  text?: string
  offset?: number
}

export interface AttachmentImageResult {
  ok: boolean
  /** Raw base64 without a data URL prefix. */
  base64?: string
  mime?: string
  error?: string
}
