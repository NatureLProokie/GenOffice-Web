/** A raw op transaction from the AI batch surface (ops are validated by the registry; coordinates are document-space EMU). */
export interface SlidesTransaction {
  ops: unknown[]
  /** atomic (default): all-or-nothing. per_op: independent, failures skip. */
  isolation?: 'atomic' | 'per_op'
  /** Validate and return the plan without touching the deck. */
  dryRun?: boolean
}

export interface SlidesTransactionResult<RenderedPage = unknown> {
  applied: boolean
  dryRun?: boolean
  /** dry-run: one line per validated op */
  plan?: string[]
  failures?: Array<{ index: number; error: string }>
  /** compact journal echo: op name, target, ids minted by additive ops */
  records?: Array<{ op: string; target?: string; created?: string[]; note?: string }>
  /** full deck after a mutation (a transaction may touch any slide) */
  slides?: RenderedPage[]
}
