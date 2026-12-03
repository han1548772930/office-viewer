import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio'
import { FOffice } from '../src/api/facade'
import { ensureWorkbookId, workbookFromInput } from '../src/api/model-utils'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model'
import { canonicalSyncContent, synchronizedModelInput } from '../src/features/collaboration/sync-content-model'

function author() {
  const model = createBlankWorkbook()
  model.id = 'confirmed-workbook'
  const sheet = model.sheets[0]!
  sheet.id = 'data'; model.activeSheetId = sheet.id
  sheet.cells['1:0'] = createCell(1, 0, 'retained author')
  sheet.mergedRanges = [{ startRow: 1, endRow: 1, startCol: 0, endCol: 1 }]
  sheet.rowHeights = { 1: 32 }; sheet.columnWidths = { 0: 120 }
  sheet.metadata = { confirmedSource: 'xlsx-import' }
  return ensureWorkbookId(model)
}

test('a canonical workbook reopens with identical content and no phantom public-axis defaults', () => {
  const source = author(), confirmed = canonicalSyncContent(source)
  expect(confirmed).not.toHaveProperty('modified')
  expect(confirmed).not.toHaveProperty('activeSheetId')
  const reopened = workbookFromInput(synchronizedModelInput(confirmed))
  expect(canonicalSyncContent(reopened)).toEqual(confirmed)
  expect(reopened.sheets[0]!.mergedRanges).toEqual(source.sheets[0]!.mergedRanges)
  expect(confirmed).not.toHaveProperty('modified')
  expect(confirmed).not.toHaveProperty('activeSheetId')
})

test('hydration retains an existing local worksheet selection without adding it to synchronized content', () => {
  const model = author(), second = createBlankSheet('Second')
  second.id = 'second'; model.sheets.push(second)
  const confirmed = canonicalSyncContent(ensureWorkbookId(model))
  const restored = workbookFromInput(synchronizedModelInput(confirmed, 'second'))
  expect(restored.activeSheetId).toBe('second')
  expect(canonicalSyncContent(restored)).toEqual(confirmed)
  expect(workbookFromInput(synchronizedModelInput(confirmed, 'deleted-sheet')).activeSheetId).toBe('data')
})

test('acknowledged workbook publication preserves structural content without creating a second history', () => {
  const studio = new OfficeStudio({ workbook: author() })
  const remote = new OfficeStudio({ workbook: author() })
  const unitId = 'confirmed-workbook'
  try {
    FOffice.newAPI(remote).getWorkbook(unitId)!.getActiveSheet()!.getRange('C5').setValue('remote value')
    const draft = remote.getWorkbookModel(unitId)!
    const confirmed = canonicalSyncContent(draft), history = studio.editor.history.captureSavepoint(unitId)
    studio.applySynchronizedContent(confirmed, { modelRevision: studio.getWorkbookRevision(unitId), historyGeneration: history.generation })
    expect(studio.getSynchronizedContent(unitId)).toEqual(confirmed)
    expect(studio.getWorkbookModel(unitId)!.sheets[0]!.mergedRanges).toEqual(draft.sheets[0]!.mergedRanges)
    expect(studio.editor.history.units[unitId]?.undo ?? []).toHaveLength(0)
    expect(studio.editor.history.units[unitId]?.redo ?? []).toHaveLength(0)
  } finally { remote.dispose(); studio.dispose() }
})
