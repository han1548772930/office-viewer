// Deferred structural/print persistence contracts. No tests have run.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createSheetPrintSettings } from '../src/features/sheet-print/sheet-print-model.ts'
import { resetWorkbookPrintSettings, transformWorkbookPrintAxisResources } from '../src/features/sheet-print/sheet-print-resources.ts'
import { unresolvedSheetPrintSource } from '../src/features/sheet-print/sheet-print-office-source.ts'
import { planWorksheetCopy } from '../src/features/sheet-workbench/sheet-worksheet-copy.ts'
import { planWorksheetRemove } from '../src/features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import { planWorkbookAxisStructureCommand } from '../src/features/sheet-workbench/sheet-axis-structure-command.ts'
import { toExcelWorkbookView, applyExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

function fixture() {
  const workbook = createBlankWorkbook(), id = workbook.sheets[0].id
  workbook.sheets.push(createBlankSheet('Peer')); workbook.printSettings = createSheetPrintSettings()
  workbook.printSettings.sheets = { [id]: { printAreas: [{ startRow: 1, endRow: 9, startCol: 0, endCol: 3 }], repeatRows: { start: 0, end: 1 }, rowBreaks: [5, 8], columnBreaks: [2] } }
  workbook.printSettings.layout.subUnitIds = [{ id, range: { startRow: 0, endRow: 4, startCol: 0, endCol: 3 } }, workbook.sheets[1].id]
  return { workbook, id }
}
test('the real axis planner shifts print areas, repeated titles, breaks and explicit targets in one candidate', () => {
  const { workbook, id } = fixture(), before = cloneModel(workbook)
  const result = planWorkbookAxisStructureCommand(workbook, id, [{ axis: 'row', kind: 'insert', start: 4, count: 2 }]).workbook
  assert.equal(result.printSettings.sheets[id].printAreas[0].endRow, 11); assert.deepEqual(result.printSettings.sheets[id].rowBreaks, [7, 10])
  assert.deepEqual(result.printSettings.sheets[id].repeatRows, { start: 0, end: 1 }); assert.equal(result.printSettings.layout.subUnitIds[0].range.endRow, 6)
  assert.deepEqual(workbook, before)
})
test('deleting every member preserves an explicit empty print area instead of requesting the whole used sheet', () => {
  const { workbook, id } = fixture(); workbook.printSettings.sheets[id].printAreas = [{ startRow: 1, endRow: 3, startCol: 0, endCol: 2 }]
  const candidate = cloneModel(workbook); transformWorkbookPrintAxisResources(candidate, workbook, id, { axis: 'row', kind: 'delete', start: 1, count: 3 })
  assert.deepEqual(candidate.printSettings.sheets[id].printAreas, [])
})
test('worksheet copy includes local print settings under the new identity and keeps selected-target membership', () => {
  const { workbook, id } = fixture(), before = cloneModel(workbook), copied = planWorksheetCopy(workbook, id, { userId: 'local-user', targetSheetId: 'printed-copy' }).workbook
  assert.deepEqual(copied.printSettings.sheets['printed-copy'], workbook.printSettings.sheets[id])
  assert.deepEqual(copied.printSettings.layout.subUnitIds, workbook.printSettings.layout.subUnitIds); assert.deepEqual(workbook, before)
})
test('worksheet deletion removes its print settings and every selection target without changing its peer', () => {
  const { workbook, id } = fixture(), candidate = planWorksheetRemove(workbook, id, 'local-user').workbook
  assert.equal(candidate.printSettings.sheets[id], undefined); assert.deepEqual(candidate.printSettings.layout.subUnitIds, [workbook.sheets[1].id])
})
test('explicit author reset removes native print ownership and reserved names while retaining other metadata', () => {
  const { workbook } = fixture(), sheet = workbook.sheets[0]
  workbook.metadata = { printOfficeSource: { retainedAuthors: [] }, localDefinedNames: [{ name: '_xlnm.Print_Area' }, { name: 'Tax', refersTo: '=2' }], custom: 'root' }
  sheet.metadata = { printOfficeSource: { version: 1 }, definedNames: [{ name: '_xlnm.Print_Titles' }, { name: 'Local' }], custom: 'sheet' }
  resetWorkbookPrintSettings(workbook)
  assert.equal(workbook.printSettings, undefined); assert.equal(workbook.metadata.printOfficeSource, undefined); assert.equal(workbook.sheets[0].metadata.printOfficeSource, undefined)
  assert.deepEqual(workbook.metadata.localDefinedNames, [{ name: 'Tax', refersTo: '=2' }]); assert.equal(workbook.sheets[0].metadata.custom, 'sheet')
})
test('view omission retains print settings while explicit null resets native metadata without mutating the source', () => {
  const { workbook } = fixture(); workbook.sheets[0].metadata = { printOfficeSource: { version: 1 } }; const before = cloneModel(workbook), view = toExcelWorkbookView(workbook)
  delete view.printSettings; assert.deepEqual(applyExcelWorkbookView(workbook, view).printSettings, workbook.printSettings)
  view.printSettings = null; const reset = applyExcelWorkbookView(workbook, view)
  assert.equal(reset.printSettings, undefined); assert.equal(reset.sheets[0].metadata.printOfficeSource, undefined); assert.deepEqual(workbook, before)
})
test('automatic structural edits keep native partial-break ambiguity until a supported explicit replacement', () => {
  const { workbook, id } = fixture(), settings = workbook.printSettings
  workbook.sheets[0].metadata = { printOfficeSource: { version: 1, baseline: { ...cloneModel(settings.sheets[id]), layout: cloneModel(settings.layout), render: cloneModel(settings.render) }, unresolved: ['SHEET_PRINT_NATIVE_PARTIAL_BREAK'] } }
  const candidate = cloneModel(workbook); transformWorkbookPrintAxisResources(candidate, workbook, id, { axis: 'row', kind: 'insert', start: 1, count: 2 })
  assert.deepEqual(unresolvedSheetPrintSource(candidate, id, candidate.printSettings), ['SHEET_PRINT_NATIVE_PARTIAL_BREAK'])
  candidate.printSettings.sheets[id].rowBreaks = [4]
  assert.deepEqual(unresolvedSheetPrintSource(candidate, id, candidate.printSettings), [])
})
