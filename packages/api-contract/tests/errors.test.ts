import { describe, expect, it } from 'vitest'
import { ApiError, fromWireError, toWireError } from '../src/index'

describe('api-contract errors', () => {
  it('round-trips an ApiError through the wire payload', () => {
    const original = new ApiError('permission-denied', 'nope', { path: '/x' })
    const restored = fromWireError(toWireError(original))
    expect(restored).toBeInstanceOf(ApiError)
    expect(restored.code).toBe('permission-denied')
    expect(restored.message).toBe('nope')
    expect(restored.data).toEqual({ path: '/x' })
  })

  it('maps unknown errors to internal', () => {
    expect(toWireError(new Error('boom'))).toEqual({ code: 'internal', message: 'boom' })
    expect(toWireError('bad')).toEqual({ code: 'internal', message: 'bad' })
  })
})