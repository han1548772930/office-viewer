import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetPrintSettings, normalizeSheetPrintSettings, normalizeSheetPrintLayout, normalizeSheetPrintRender, normalizeSheetPrintRange, sheetPrintPageSize, sheetPrintMargins } from '../src/features/sheet-print/sheet-print-model.ts'
import { sheetPrintCommandInput, sheetPrintSettingsForCommand } from '../src/features/sheet-print/sheet-print-commands.ts'
import { formatSheetPrintRanges, parseSheetPrintRanges, parseSheetPrintRepeat, parseSheetPrintBreaks } from '../src/features/sheet-print/sheet-print-ui.ts'

// Deferred DTO and user-input contracts. These tests have not been executed.
test('fixed print defaults retain unlimited counts without writing Infinity into snapshots', () => {
  const value = createSheetPrintSettings()
  assert.equal(value.layout.area, 'CurrentSheet'); assert.equal(value.layout.paperSize, 'A4'); assert.deepEqual(value.layout.freeze, ['Row', 'Column'])
  assert.equal(value.layout.maxRowsEachPage, null); assert.equal(value.render.hAlign, 'Middle'); assert.equal(value.render.gridlines, true)
  assert.deepEqual(JSON.parse(JSON.stringify(value)), value)
})
test('Infinity is accepted only for maximum page row/column counts', () => {
  assert.equal(normalizeSheetPrintLayout({ maxRowsEachPage: Infinity }).maxRowsEachPage, null)
  for (const patch of [{ customScale: Infinity }, { maxRowsEachPage: -Infinity }, { maxRowsEachPage: 0 }, { maxColumnsEachPage: 1.5 }]) assert.throws(() => normalizeSheetPrintLayout(patch))
})
test('unknown fields, getters, symbols and invalid Unicode reject before external getters run', () => {
  let calls = 0; const value = {}; Object.defineProperty(value, 'area', { enumerable: true, get() { calls++; return 'Workbook' } })
  assert.throws(() => normalizeSheetPrintLayout(value)); assert.equal(calls, 0)
  for (const patch of [{ extra: true }, { [Symbol('key')]: 1 }, { subUnitIds: ['\ud800'] }]) assert.throws(() => normalizeSheetPrintLayout(patch))
})
test('public column aliases normalize while conflicting aliases and reversed coordinates reject', () => {
  assert.deepEqual(normalizeSheetPrintRange({ startRow: 1, endRow: 2, startColumn: 3, endColumn: 4 }), { startRow: 1, endRow: 2, startCol: 3, endCol: 4 })
  assert.throws(() => normalizeSheetPrintRange({ startRow: 0, endRow: 1, startCol: 0, startColumn: 2, endCol: 1 }))
  assert.throws(() => normalizeSheetPrintRange({ startRow: 2, endRow: 1, startCol: 0, endCol: 1 }))
})
test('custom paper dimensions are explicit and regular paper obeys orientation', () => {
  assert.deepEqual(sheetPrintPageSize(normalizeSheetPrintLayout({ pageSizeCustom: { w: 200, h: 400 }, direction: 'Landscape' })), { w: 200, h: 400 })
  assert.deepEqual(sheetPrintPageSize(normalizeSheetPrintLayout({ direction: 'Landscape' })), { w: 1124, h: 794 })
})
test('fixed margins are detached and reject a paper without body space', () => {
  const config = normalizeSheetPrintLayout({ margin: 'Narrow' }), first = sheetPrintMargins(config); first.left = 1
  assert.equal(sheetPrintMargins(config).left, 19)
  assert.throws(() => normalizeSheetPrintLayout({ margin: 'Custom', marginCustom: { top: 1000, bottom: 1000, left: 0, right: 0 } }))
})
test('partial updates validate against the current paper rather than an unrelated A4 default', () => {
  const source = createSheetPrintSettings(); source.layout.pageSizeCustom = { w: 3000, h: 3000 }
  const input = sheetPrintCommandInput({ unitId: 'book', layoutConfig: { margin: 'Custom', marginCustom: { top: 1000, bottom: 1000, left: 0, right: 0 } } })
  assert.equal(sheetPrintSettingsForCommand(source, input).layout.margin, 'Custom')
})
test('workbook updates replace only matching per-sheet overrides and keep native regions', () => {
  const source = createSheetPrintSettings(); source.sheets = { s: { layout: { scale: 'FitWidth', direction: 'Landscape' }, printAreas: [{ startRow: 0, endRow: 5, startCol: 0, endCol: 3 }] } }
  const result = sheetPrintSettingsForCommand(source, { unitId: 'book', layoutConfig: { scale: 'FitPage' } })
  assert.equal(result.sheets.s.layout.scale, undefined); assert.equal(result.sheets.s.layout.direction, 'Landscape'); assert.deepEqual(result.sheets.s.printAreas, source.sheets.s.printAreas)
  assert.equal(source.sheets.s.layout.scale, 'FitWidth')
})
test('legal prototype-looking sheet IDs are own dictionary keys', () => {
  const source = { version: 1, sheets: JSON.parse('{"__proto__":{"firstPageNumber":7},"constructor":{"firstPageNumber":9}}') }, value = normalizeSheetPrintSettings(source)
  assert.equal(Object.getPrototypeOf(value.sheets), null); assert.equal(value.sheets.__proto__.firstPageNumber, 7); assert.equal(value.sheets.constructor.firstPageNumber, 9)
})
test('duplicate manual breaks canonicalize, while illegal regions and page numbers reject', () => {
  const value = normalizeSheetPrintSettings({ version: 1, sheets: { s: { rowBreaks: [10, 3, 10] } } }); assert.deepEqual(value.sheets.s.rowBreaks, [3, 10])
  for (const patch of [{ rowBreaks: [0] }, { firstPageNumber: 32768 }, { repeatRows: { start: 5, end: 4 } }]) assert.throws(() => normalizeSheetPrintSettings({ version: 1, sheets: { s: patch } }))
})
test('UI address parsing supports disjoint absolute areas and roundtrips their coordinates', () => {
  const value = parseSheetPrintRanges('$A$1:$D$20; F2:H4'); assert.equal(formatSheetPrintRanges(value), 'A1:D20; F2:H4')
  assert.deepEqual(parseSheetPrintRepeat('$A:$C', 'column'), { start: 0, end: 2 }); assert.deepEqual(parseSheetPrintRepeat('1:3', 'row'), { start: 0, end: 2 })
  assert.deepEqual(parseSheetPrintBreaks('21, 41,21', 'row'), [20, 40]); assert.throws(() => parseSheetPrintBreaks('1', 'row'))
})
test('render profiles preserve six independent header/footer sections and intentional watermark disable', () => {
  const value = normalizeSheetPrintRender({ watermark: null, isCustomHeaderFooter: true, headerFooterSetting: { topLeft: '<literal>', topCenter: '@Page', topRight: '右', bottomLeft: '', bottomCenter: '', bottomRight: '@TimeD' } })
  assert.equal(value.watermark, null); assert.equal(value.headerFooterSetting.topLeft, '<literal>'); assert.equal(value.headerFooterSetting.bottomRight, '@TimeD')
})

test('per-sheet print error modes survive command normalization without leaking to another sheet', () => {
  for (const mode of ['displayed', 'blank', 'dash', 'NA']) {
    const settings = normalizeSheetPrintSettings({ version: 1, sheets: { left: { printErrors: mode }, right: {} } })
    assert.equal(settings.sheets.left.printErrors, mode); assert.equal(settings.sheets.right.printErrors, undefined)
  }
  for (const mode of ['na', 'error', 0, null]) assert.throws(() => normalizeSheetPrintSettings({ version: 1, sheets: { left: { printErrors: mode } } }))
})

test('per-sheet printer flags distinguish an explicit reset from an absent setting', () => {
  const input = { version: 1, sheets: { first: { blackAndWhite: true, draft: false }, second: { draft: true }, third: {} } }
  const normalized = normalizeSheetPrintSettings(input)
  assert.deepEqual(normalized.sheets.first, input.sheets.first)
  assert.equal(normalized.sheets.second.blackAndWhite, undefined)
  assert.equal(Object.hasOwn(normalized.sheets.third, 'draft'), false)
  for (const key of ['blackAndWhite', 'draft']) for (const invalid of ['0', 1, null]) {
    assert.throws(() => normalizeSheetPrintSettings({ version: 1, sheets: { first: { [key]: invalid } } }))
  }
})

test('area drafts keep pending input separate from applied page settings and reject malformed references', async () => {
  const { sheetPrintAreaDraft, applySheetPrintAreaDraft } = await import('../src/features/sheet-print/sheet-print-ui.ts')
  const before = { repeatRows: { start: 0, end: 1 }, blackAndWhite: false, firstPageNumber: 5 }
  const pending = { ...sheetPrintAreaDraft(before), rangeText: '$A$1:B2; C4:D5', repeatRows: '', rowBreaks: ' 4, 3, 4 ' }
  const current = applySheetPrintAreaDraft({ ...before, printErrors: 'dash' }, pending)
  assert.equal(current.printErrors, 'dash'); assert.equal(current.blackAndWhite, false)
  assert.equal(current.firstPageNumber, 5); assert.equal(current.repeatRows, undefined)
  assert.deepEqual(current.rowBreaks, [2, 3]); assert.equal(sheetPrintAreaDraft(current).rangeText, 'A1:B2; C4:D5')
  assert.equal(sheetPrintAreaDraft(before).repeatRows, '1:2')
  for (const rangeText of ['A$$1:B2', 'A1$:B2', 'A1:Sheet!B2']) assert.throws(() => applySheetPrintAreaDraft(before, { ...pending, rangeText }))
  for (const rowBreaks of ['1e2', '0xA', '2.5']) assert.throws(() => applySheetPrintAreaDraft(before, { ...pending, rowBreaks }))
})


test('native note placement preserves absent and explicit none separately from error rendering', () => {
  const value = createSheetPrintSettings()
  value.sheets = { first: { printErrors: 'NA' }, second: { cellComments: 'none' } }
  for (const mode of ['asDisplayed', 'atEnd', 'none']) {
    value.sheets.second.cellComments = mode
    const normalized = normalizeSheetPrintSettings(value)
    assert.equal(Object.hasOwn(normalized.sheets.first, 'cellComments'), false)
    assert.equal(normalized.sheets.first.printErrors, 'NA')
    assert.equal(normalized.sheets.second.cellComments, mode)
  }
  for (const invalid of [null, true, 'inline', 'SheetEnd']) {
    value.sheets.second.cellComments = invalid
    assert.throws(() => normalizeSheetPrintSettings(value))
  }
})
