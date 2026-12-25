import { existsSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { basename, extname, join } from 'node:path'
import { mergeDataFromRows, type MergeRecord } from '@genoffice/docx-engine'
import { decodeCsvBuffer, parseCsv } from '@genoffice/xlsx-gateway/gateway/csv-import'
import { readSheetRows } from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'

export interface MergeDataSource {
  path: string
  name: string
  fields: string[]
  records: MergeRecord[]
}

export const MERGE_DATA_SOURCE_EXTENSIONS = ['xlsx', 'csv'] as const

export async function readMergeDataSource(path: string): Promise<MergeDataSource> {
  const extension = extname(path).toLowerCase()
  const bytes = await readFile(path)
  const rows =
    extension === '.csv'
      ? parseCsv(decodeCsvBuffer(bytes))
      : extension === '.xlsx'
        ? await readSheetRows(bytes)
        : null
  if (!rows) throw new Error('unsupported data source: ' + (extension || path))
  const data = mergeDataFromRows(namedHeaders(rows))
  return {
    path,
    name: basename(path),
    fields: [...data.fields],
    records: [...data.records],
  }
}

function namedHeaders(rows: readonly (readonly string[])[]): readonly (readonly string[])[] {
  const header = rows[0]
  if (!header) return []
  const seen = new Map<string, number>()
  const names = header.map((raw, index) => {
    const name = raw.trim() || 'Column' + (index + 1)
    const count = seen.get(name) ?? 0
    seen.set(name, count + 1)
    return count === 0 ? name : name + (count + 1)
  })
  return [names, ...rows.slice(1)]
}

export function mergeOutputFileName(name: string): string {
  const base = name
    .split(/[\\/]/)
    .pop()!
    .replace(/[\\/:*?"<>|]/g, '_')
    .trim()
  const safe = base === '' || base === '.' || base === '..' ? 'document' : base
  return safe.toLowerCase().endsWith('.docx') ? safe : safe + '.docx'
}

export function mergeOutputPath(dir: string, name: string): string {
  const fileName = mergeOutputFileName(name)
  const dot = fileName.lastIndexOf('.')
  const base = dot > 0 ? fileName.slice(0, dot) : fileName
  const ext = dot > 0 ? fileName.slice(dot) : ''
  let candidate = join(dir, fileName)
  for (let suffix = 2; existsSync(candidate); suffix += 1) {
    candidate = join(dir, base + '-' + suffix + ext)
  }
  return candidate
}
