import { describe, expect, it } from 'vitest'
import { WorkbookSaveTransferStore } from '../src/workbook-save-transfers'

describe('workbook save transfers', () => {
  it('accepts ordered chunks and consumes a complete transfer once', () => {
    const transfers = new WorkbookSaveTransferStore()
    transfers.begin({ sessionId: 'session-1', transferId: 'transfer-1', total: 2 })
    transfers.addChunk({
      sessionId: 'session-1',
      transferId: 'transfer-1',
      seq: 0,
      editsJson: JSON.stringify([
        { sheetId: 'sheet-a', row: 0, column: 0, writeValue: true, value: 'A1' },
        { sheetId: 'sheet-a', row: 0, column: 1, writeValue: true, value: 'B1' },
      ]),
    })

    expect(transfers.take('transfer-1', 'session-1')).toHaveLength(2)
    expect(() => transfers.take('transfer-1', 'session-1')).toThrow('Unknown save transfer.')
    transfers.dispose()
  })

  it('discards a transfer that receives chunks out of order', () => {
    const transfers = new WorkbookSaveTransferStore()
    transfers.begin({ sessionId: 'session-1', transferId: 'transfer-2', total: 1 })

    expect(() =>
      transfers.addChunk({
        sessionId: 'session-1',
        transferId: 'transfer-2',
        seq: 1,
        editsJson: JSON.stringify([{ sheetId: 'sheet-a' }]),
      }),
    ).toThrow('Save transfer chunk out of order.')
    expect(() => transfers.take('transfer-2', 'session-1')).toThrow('Unknown save transfer.')
    transfers.dispose()
  })
})
