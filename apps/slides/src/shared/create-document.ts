export {
  SLIDES_CREATE_DOCUMENT_TYPES as CREATE_DOCUMENT_TYPES,
  MAX_SLIDES_CREATE_DOCUMENT_TITLE_CHARS as MAX_CREATE_DOCUMENT_TITLE_CHARS,
  MAX_SLIDES_CREATE_DOCUMENT_CONTENT_CHARS as MAX_CREATE_DOCUMENT_CONTENT_CHARS,
  isSlidesCreateDocumentType as isCreateDocumentType,
  parseSlidesCreateDocumentRequest as parseCreateDocumentRequest,
  type SlidesCreateDocumentRequest as CreateDocumentRequest,
  type CreateDocumentResult,
} from '@genoffice/api-contract'
import { API_METHODS, type SlidesCreateDocumentRequest } from '@genoffice/api-contract'

export const CREATE_DOCUMENT_CHANNEL = API_METHODS.slidesCreateDocument
export type CreateDocumentType = SlidesCreateDocumentRequest['type']
