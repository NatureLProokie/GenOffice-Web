import { describe, expect, it } from 'vitest'
import { MAX_MERGE_TOTAL_BYTES, readMergeInputs } from '../src/pdf/merge-inputs'

function fakeIo(sizes: Record<string, number>) {
  const reads: string[] = []
  return {
    reads,
    io: {
      stat: async (path: string) => ({ size: sizes[path] ?? 0 }),
      readFile: async (path: string) => {
        reads.push(path)
        return Buffer.from(`bytes:${path}`)
      },
    },
  }
}

describe('readMergeInputs', () => {
  it('checks the aggregate size before reading any input', async () => {
    const io = fakeIo({ base: 100, large: MAX_MERGE_TOTAL_BYTES })
    await expect(readMergeInputs('base', ['large'], io.io)).rejects.toThrow(
      /over the 1024 MB merge limit/,
    )
    expect(io.reads).toEqual([])
  })

  it('reads attachments sequentially and then the current document', async () => {
    const io = fakeIo({ base: 100, first: 200, second: 300 })
    const result = await readMergeInputs('base', ['first', 'second'], io.io)
    expect(io.reads).toEqual(['first', 'second', 'base'])
    expect(result.others.map((bytes) => Buffer.from(bytes).toString())).toEqual([
      'bytes:first',
      'bytes:second',
    ])
    expect(Buffer.from(result.base).toString()).toBe('bytes:base')
  })
})
