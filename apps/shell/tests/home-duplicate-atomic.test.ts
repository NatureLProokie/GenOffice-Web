import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

const source = readFileSync(join(__dirname, '../src/main/index.ts'), 'utf8')
const homeService = readFileSync(
  join(__dirname, '../../..', 'packages/backend-core/src/home-service.ts'),
  'utf8',
)

function section(text: string, start: string, end: string): string {
  const at = text.indexOf(start)
  return at < 0 ? '' : text.slice(at, text.indexOf(end, at))
}

const newSheetTab = section(source, 'async function newSheetTab', 'function surfaceNewTabError')
const newPdfTab = section(source, 'async function newPdfTab', 'function startQueuedWorkbookNudge')
const drafts = readFileSync(
  join(__dirname, '../../../packages/backend-core/src/workbook-drafts.ts'),
  'utf8',
)
const blankPdf = readFileSync(
  join(__dirname, '../../../packages/backend-core/src/pdf/blank-pdf.ts'),
  'utf8',
)
const duplicateFile = section(
  homeService,
  'HOME_CHANNELS.duplicateFile',
  'HOME_CHANNELS.deleteFiles',
)
const sharedDuplicate = readFileSync(
  join(__dirname, '../../..', 'packages/backend-core/src/tab-duplicate.ts'),
  'utf8',
)
const duplicateWrapper = section(source, 'function duplicateFile(', 'function tabMenuActions')
const mcpBlankSheet = section(
  source,
  'async function openBlankSheetsTabForMcp',
  'const tabId = tabManager',
)

describe('Home file creation is atomic', () => {
  it('publishes a blank spreadsheet through a temporary file', () => {
    expect(newSheetTab).toContain('await sheetDrafts.create(')
    expect(drafts).toMatch(/await atomicWriteFile\(path,\s*bytes\)/)
    expect(drafts).toMatch(/await atomicCreateFile\(suggestion,\s*bytes\)/)
    expect(newSheetTab).not.toMatch(/writeFileSync\(/)
  })

  it('publishes the MCP blank spreadsheet through a temporary file', () => {
    expect(mcpBlankSheet).toMatch(
      /await sheetDrafts.create\([^)]*\(\),[\s\S]*?undefined,\s*true\s*\)/,
    )
    expect(drafts).toMatch(/await atomicCreateFile\(suggestion,\s*bytes\)/)
    expect(mcpBlankSheet).not.toMatch(/writeFileSync\(/)
  })

  it('publishes a blank PDF through a temporary file', () => {
    expect(newPdfTab).toContain('await createBlankPdfFile(')
    expect(blankPdf).toContain('await atomicCreateFile(path, bytes)')
    expect(newPdfTab).not.toMatch(/writeFileSync\(filePath/)
  })

  it('publishes a duplicate through a temporary file', () => {
    expect(duplicateFile).toContain('await duplicateFile(path)')
    expect(sharedDuplicate).toContain('await atomicCopyFile(path, target)')
    expect(sharedDuplicate).not.toMatch(/copyFileSync\(path, target\)/)
    // a kernel copy, never the whole file through renderer-visible memory
    expect(sharedDuplicate).not.toMatch(/readFileSync\(path\)/)
  })
})

describe('Home duplicate error handling', () => {
  it('localizes a failed duplicate instead of letting the raw error escape', () => {
    expect(homeService).toContain('hooks.fileDialogError?.(labels.errDuplicateFailed, error)')
    expect(source).toContain(
      'fileDialogError: (title, error) => showErrorDialog(shellWindow, title, error)',
    )
    expect(source).toContain("errDuplicateFailed: tm('errDuplicateFailed')")
    expect(sharedDuplicate).toMatch(/catch \(error\) \{[\s\S]*?deps.onError\(error\)[\s\S]*?return/)
  })

  it('does not record a recent for a duplicate that was never written', () => {
    const write = sharedDuplicate.indexOf('await atomicCopyFile(path, target)')
    const catchBlock = sharedDuplicate.indexOf('catch (error)')
    const record = sharedDuplicate.indexOf('deps.recordRecentFile(target)')
    expect(catchBlock).toBeGreaterThan(write)
    expect(record).toBeGreaterThan(catchBlock)
  })

  it('still returns void to the renderer', () => {
    expect(duplicateFile).toMatch(/HOME_CHANNELS\.duplicateFile, async \(path\)/)
    expect(duplicateFile).not.toContain('return target')
    expect(duplicateWrapper).toContain('duplicateDocumentFile(path, {')
  })
})
