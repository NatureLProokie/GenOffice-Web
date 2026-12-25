import { readFile, stat } from 'node:fs/promises'

export interface MergeInputIo {
  stat(path: string): Promise<{ size: number }>
  readFile(path: string): Promise<Uint8Array>
}

/** Budget all inputs before reading; read each selected file sequentially. */
export const MAX_MERGE_TOTAL_BYTES = 1_073_741_824

export async function readMergeInputs(
  basePath: string,
  pickedPaths: readonly string[],
  io: MergeInputIo = { stat, readFile },
): Promise<{ base: Uint8Array; others: Uint8Array[] }> {
  const asMb = (bytes: number): number => Math.round(bytes / (1024 * 1024))
  let totalBytes = 0
  for (const input of [basePath, ...pickedPaths]) {
    totalBytes += (await io.stat(input)).size
    if (totalBytes > MAX_MERGE_TOTAL_BYTES) {
      throw new Error(
        `pdf: merge too large — the selected files total ${asMb(totalBytes)} MB, ` +
          `over the ${asMb(MAX_MERGE_TOTAL_BYTES)} MB merge limit`,
      )
    }
  }
  const others: Uint8Array[] = []
  for (const path of pickedPaths) others.push(new Uint8Array(await io.readFile(path)))
  return { base: new Uint8Array(await io.readFile(basePath)), others }
}
