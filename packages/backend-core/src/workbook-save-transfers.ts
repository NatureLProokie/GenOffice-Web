interface WorkbookEdit {
  sheetId: string
  [key: string]: unknown
}

interface PendingTransfer {
  sessionId: string
  total: number
  chunks: WorkbookEdit[][]
  received: number
  lastActivityMs: number
}

const MAX_SAVE_EDITS_TOTAL = 10_000_000
const MAX_OPEN_TRANSFERS = 4
const TRANSFER_IDLE_EXPIRY_MS = 120_000

/** Stores the large edit payloads streamed before a workbook save request. */
export class WorkbookSaveTransferStore {
  private readonly transfers = new Map<string, PendingTransfer>()
  private sweepTimer: ReturnType<typeof setInterval> | null = null

  begin(request: { sessionId: string; transferId: string; total: number }): void {
    this.sweep()
    if (!request.sessionId || !request.transferId || !Number.isSafeInteger(request.total)) {
      throw new Error('Invalid save transfer request.')
    }
    if (request.total <= 0 || request.total > MAX_SAVE_EDITS_TOTAL) {
      throw new Error('Invalid save transfer size.')
    }
    if (this.transfers.has(request.transferId)) throw new Error('Save transfer already exists.')
    if (this.transfers.size >= MAX_OPEN_TRANSFERS) throw new Error('Too many open save transfers.')
    this.transfers.set(request.transferId, {
      sessionId: request.sessionId,
      total: request.total,
      chunks: [],
      received: 0,
      lastActivityMs: Date.now(),
    })
    this.syncSweepTimer()
  }

  addChunk(request: {
    sessionId: string
    transferId: string
    seq: number
    editsJson: string
  }): void {
    this.sweep()
    const transfer = this.transfers.get(request.transferId)
    if (!transfer || transfer.sessionId !== request.sessionId)
      throw new Error('Unknown save transfer.')
    if (!Number.isSafeInteger(request.seq) || request.seq !== transfer.chunks.length) {
      this.discard(request.transferId, request.sessionId)
      throw new Error('Save transfer chunk out of order.')
    }
    if (typeof request.editsJson !== 'string' || request.editsJson.length < 2) {
      this.discard(request.transferId, request.sessionId)
      throw new Error('Invalid save transfer chunk edits.')
    }

    const parsed: unknown = JSON.parse(request.editsJson)
    if (!Array.isArray(parsed)) throw new Error('Invalid save transfer chunk edits.')
    const edits = parsed.map((value): WorkbookEdit => {
      if (value === null || typeof value !== 'object' || Array.isArray(value)) {
        throw new Error('Invalid workbook cell edit.')
      }
      const edit = value as Record<string, unknown>
      if (typeof edit.sheetId !== 'string' || !edit.sheetId)
        throw new Error('Invalid workbook cell edit.')
      return edit as WorkbookEdit
    })
    if (
      transfer.received + edits.length > transfer.total ||
      transfer.received + edits.length > MAX_SAVE_EDITS_TOTAL
    ) {
      this.discard(request.transferId, request.sessionId)
      throw new Error('Save transfer exceeds its declared size.')
    }
    transfer.chunks.push(internSheetIds(edits))
    transfer.received += edits.length
    transfer.lastActivityMs = Date.now()
  }

  take(transferId: string, sessionId: string): WorkbookEdit[] {
    const transfer = this.transfers.get(transferId)
    if (!transfer || transfer.sessionId !== sessionId) throw new Error('Unknown save transfer.')
    this.discard(transferId, sessionId)
    if (transfer.received !== transfer.total) throw new Error('Save transfer is incomplete.')
    return transfer.chunks.flat()
  }

  discard(transferId: string, sessionId: string): void {
    const transfer = this.transfers.get(transferId)
    if (transfer && transfer.sessionId === sessionId) this.transfers.delete(transferId)
    this.syncSweepTimer()
  }

  discardSession(sessionId: string): void {
    for (const [transferId, transfer] of this.transfers) {
      if (transfer.sessionId === sessionId) this.transfers.delete(transferId)
    }
    this.syncSweepTimer()
  }

  dispose(): void {
    this.transfers.clear()
    this.syncSweepTimer()
  }

  private sweep(): void {
    const now = Date.now()
    for (const [transferId, transfer] of this.transfers) {
      if (now - transfer.lastActivityMs > TRANSFER_IDLE_EXPIRY_MS) this.transfers.delete(transferId)
    }
    this.syncSweepTimer()
  }

  private syncSweepTimer(): void {
    if (this.transfers.size > 0 && this.sweepTimer === null) {
      this.sweepTimer = setInterval(() => this.sweep(), TRANSFER_IDLE_EXPIRY_MS / 4)
      this.sweepTimer.unref?.()
    } else if (this.transfers.size === 0 && this.sweepTimer !== null) {
      clearInterval(this.sweepTimer)
      this.sweepTimer = null
    }
  }
}

function internSheetIds(edits: WorkbookEdit[]): WorkbookEdit[] {
  const interned = new Map<string, string>()
  for (const edit of edits) {
    const existing = interned.get(edit.sheetId)
    if (existing === undefined) interned.set(edit.sheetId, edit.sheetId)
    else edit.sheetId = existing
  }
  return edits
}
