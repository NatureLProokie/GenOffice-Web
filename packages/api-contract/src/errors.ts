export type ApiErrorCode =
  | 'invalid-argument'
  | 'not-found'
  | 'permission-denied'
  | 'not-implemented'
  | 'internal'

export interface ApiErrorPayload {
  code: ApiErrorCode
  message: string
  data?: unknown
}

/** Transport-neutral error carried across every adapter. */
export class ApiError extends Error {
  readonly code: ApiErrorCode
  readonly data?: unknown

  constructor(code: ApiErrorCode, message: string, data?: unknown) {
    super(message)
    this.name = 'ApiError'
    this.code = code
    this.data = data
  }
}

export function toApiError(error: unknown): ApiError {
  if (error instanceof ApiError) return error
  if (error instanceof Error) return new ApiError('internal', error.message)
  return new ApiError('internal', String(error))
}

export function toWireError(error: unknown): ApiErrorPayload {
  const apiError = toApiError(error)
  return {
    code: apiError.code,
    message: apiError.message,
    ...(apiError.data === undefined ? {} : { data: apiError.data }),
  }
}

export function fromWireError(payload: ApiErrorPayload): ApiError {
  return new ApiError(payload.code, payload.message, payload.data)
}