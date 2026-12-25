export interface WorkbookCreateDocumentRequest {
  type: 'csv' | 'xlsx' | 'docx' | 'pdf' | 'md' | 'html'
  title: string
  content: string
  sheetName?: string
}

export const SLIDES_CREATE_DOCUMENT_TYPES = ['docx', 'pdf', 'md', 'html'] as const

export interface SlidesCreateDocumentRequest {
  type: (typeof SLIDES_CREATE_DOCUMENT_TYPES)[number]
  title: string
  content: string
}

export interface CreateDocumentResult {
  ok: boolean
  path?: string
  error?: string
}

export const MAX_SLIDES_CREATE_DOCUMENT_TITLE_CHARS = 200
export const MAX_SLIDES_CREATE_DOCUMENT_CONTENT_CHARS = 2_000_000

export function isSlidesCreateDocumentType(value: unknown): value is SlidesCreateDocumentRequest['type'] {
  return (SLIDES_CREATE_DOCUMENT_TYPES as readonly unknown[]).includes(value)
}

export function parseSlidesCreateDocumentRequest(request: unknown): SlidesCreateDocumentRequest | null {
  if (!request || typeof request !== 'object') return null
  const { type, title, content } = request as Record<string, unknown>
  if (!isSlidesCreateDocumentType(type)) return null
  if (
    typeof title !== 'string' ||
    title.trim() === '' ||
    title.length > MAX_SLIDES_CREATE_DOCUMENT_TITLE_CHARS
  )
    return null
  if (
    typeof content !== 'string' ||
    content.trim() === '' ||
    content.length > MAX_SLIDES_CREATE_DOCUMENT_CONTENT_CHARS
  )
    return null
  return { type, title: title.trim(), content }
}
