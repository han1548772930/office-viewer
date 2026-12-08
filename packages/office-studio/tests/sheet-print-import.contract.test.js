// Deferred identity/source contracts. Test execution is intentionally postponed.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createSheetPrintSettings } from '../src/features/sheet-print/sheet-print-model.ts'
import { applyImportedWorkbookPrintSettings } from '../src/parser/workbookPrintSettings.ts'
import { unresolvedSheetPrintSource } from '../src/features/sheet-print/sheet-print-office-source.ts'
import { ensureWorkbookId } from '../src/api/model-utils.ts'

function fixture() {
  const workbook = createBlankWorkbook(); workbook.sheets[0].name = 'Reopened'; workbook.sheets.push(createBlankSheet('Hidden')); workbook.sheets[1].visible = false
  const settings = createSheetPrintSettings()
  settings.layout.subUnitIds = [{ id: 'author-A', range: { startRow: 1, endRow: 9, startCol: 0, endCol: 3 } }, 'author-B']
  settings.sheets = { 'author-A': { printAreas: [{ startRow: 1, endRow: 9, startCol: 0, endCol: 3 }] }, 'author-B': { layout: { paperSize: 'Letter' } } }
  const raw = { version: 1, settings, sheets: [
    { id: 'author-A', officeSheetId: 37, sheetName: 'Reopened', native: { version: 1, nodes: { pageSetup: '<pageSetup xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" paperSize="9"/>' }, definedNames: {} }, baseline: { layout: settings.layout, render: settings.render, ...settings.sheets['author-A'] }, unresolved: [] },
    { id: 'author-B', officeSheetId: 8, sheetName: 'Hidden', native: { version: 1, nodes: {}, definedNames: {} }, baseline: { layout: { ...settings.layout, paperSize: 'Letter' }, render: settings.render }, unresolved: [] },
  ], retainedAuthors: [] }
  return { workbook, raw }
}
test('native sheet IDs and historical author IDs rebind to this opening’s canonical IDs', () => {
  const { workbook, raw } = fixture(), before = cloneModel(raw)
  workbook.sheets.reverse()
  applyImportedWorkbookPrintSettings(workbook, raw, [])
  const reopened = workbook.sheets.find(sheet => sheet.name === 'Reopened'), hidden = workbook.sheets.find(sheet => sheet.name === 'Hidden')
  assert.deepEqual(Object.keys(workbook.printSettings.sheets).sort(), [reopened.id, hidden.id].sort())
  assert.equal(workbook.printSettings.layout.subUnitIds[0].id, reopened.id); assert.equal(workbook.printSettings.layout.subUnitIds[1], hidden.id)
  assert.equal(reopened.metadata.printOfficeSource.officeSheetId, 37); assert.deepEqual(raw, before)
})
test('duplicate or missing native identities reject the whole import before metadata is applied', () => {
  for (const edit of [raw => { raw.sheets[1].id = raw.sheets[0].id }, raw => { raw.sheets[1].officeSheetId = 37 }, raw => { raw.sheets[1].sheetName = 'Missing' }, raw => { raw.settings.sheets.missing = {} }]) {
    const { workbook, raw } = fixture(); edit(raw); const before = cloneModel(workbook)
    assert.throws(() => applyImportedWorkbookPrintSettings(workbook, raw, []), /SHEET_PRINT_SOURCE_INVALID/); assert.deepEqual(workbook, before)
  }
})
test('retained stale authors stay in source metadata and never replace the active print settings', () => {
  const { workbook, raw } = fixture(), old = createSheetPrintSettings(); old.layout.paperSize = 'A3'; raw.retainedAuthors = [old]
  applyImportedWorkbookPrintSettings(workbook, raw, [])
  assert.equal(workbook.printSettings.layout.paperSize, 'A4'); assert.equal(workbook.metadata.printOfficeSource.retainedAuthors[0].layout.paperSize, 'A3')
})
test('import metadata validates accessors, native fragments, array holes and diagnostic types', () => {
  let reads = 0
  for (const edit of [raw => { Object.defineProperty(raw.sheets[0], 'native', { enumerable: true, get() { reads++; throw Error('getter') } }) },
    raw => { raw.sheets[0].native.nodes.foreign = '<foreign/>' }, raw => { raw.sheets[0].unresolved = [null] }, raw => { raw.sheets[0].unresolved = Array(1) }]) {
    const { workbook, raw } = fixture(); edit(raw); assert.throws(() => applyImportedWorkbookPrintSettings(workbook, raw, []), /SHEET_PRINT_SOURCE_INVALID/)
  }
  assert.equal(reads, 0)
})
test('legacy canonical input maps raw worksheet IDs instead of assuming newly generated IDs', () => {
  const workbook = createBlankWorkbook(), settings = createSheetPrintSettings(); settings.sheets = { old: { rowBreaks: [3] } }; settings.layout.subUnitIds = ['old']
  applyImportedWorkbookPrintSettings(workbook, settings, [{ id: 'old', name: workbook.sheets[0].name }])
  assert.deepEqual(workbook.printSettings.sheets[workbook.sheets[0].id].rowBreaks, [3]); assert.equal(workbook.printSettings.layout.subUnitIds[0], workbook.sheets[0].id)
})
test('an unchanged unknown native paper size remains unresolved after default composition', () => {
  const { workbook, raw } = fixture(); raw.sheets[0].unresolved = ['SHEET_PRINT_PAPER_SIZE_UNMAPPED']; applyImportedWorkbookPrintSettings(workbook, raw, [])
  const sheet = workbook.sheets[0]
  assert.deepEqual(unresolvedSheetPrintSource(workbook, sheet.id, workbook.printSettings), ['SHEET_PRINT_PAPER_SIZE_UNMAPPED'])
  const supported = cloneModel(workbook.printSettings); supported.sheets[sheet.id].layout = { paperSize: 'A3' }
  assert.deepEqual(unresolvedSheetPrintSource(workbook, sheet.id, supported), [])
})
test('explicit print-area replacement clears only the corresponding native ambiguity', () => {
  const { workbook, raw } = fixture(); raw.sheets[0].unresolved = ['SHEET_PRINT_NATIVE_DYNAMIC_AREA', 'SHEET_PRINT_NATIVE_RICH_HEADER']; applyImportedWorkbookPrintSettings(workbook, raw, [])
  const settings = cloneModel(workbook.printSettings); settings.sheets[workbook.sheets[0].id].printAreas = []
  assert.deepEqual(unresolvedSheetPrintSource(workbook, workbook.sheets[0].id, settings), ['SHEET_PRINT_NATIVE_RICH_HEADER'])
})
test('legacy public snapshots restore retained fit counts without overriding later authored changes', () => {
  const { workbook, raw } = fixture()
  const entry = raw.sheets[0], namespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  entry.baseline.layout = { ...entry.baseline.layout, scale: 'FitWidth' }
  raw.settings.sheets['author-A'].layout = { scale: 'FitWidth' }
  entry.native.nodes = { pageSetup: `<pageSetup xmlns="${namespace}" fitToWidth="3" fitToHeight="0"/>`,
    pageSetUpPr: `<pageSetUpPr xmlns="${namespace}" fitToPage="1"/>` }
  entry.unresolved = ['SHEET_PRINT_NATIVE_MULTI_PAGE_FIT']
  applyImportedWorkbookPrintSettings(workbook, raw, [])
  const id = workbook.sheets[0].id, previous = cloneModel(workbook.printSettings)
  const reopened = ensureWorkbookId(workbook)
  assert.deepEqual(reopened.printSettings.sheets[id].layout, { scale: 'FitPages', fitToPages: { width: 3, height: 0 } })
  assert.deepEqual(unresolvedSheetPrintSource(reopened, id, reopened.printSettings), [])
  assert.deepEqual(cloneModel(workbook.printSettings), previous)
  workbook.printSettings.sheets[id].layout = { scale: 'Custom', customScale: 0.6 }
  assert.deepEqual(ensureWorkbookId(workbook).printSettings.sheets[id].layout, { scale: 'Custom', customScale: 0.6 })
})
