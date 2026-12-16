import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { sheetFontScript, sheetFontScriptCssValue, sheetFontScriptPublicValue } from '../src/features/sheet-workbench/sheet-font-script.ts'
import { applySheetFontFormatCommand, applySheetViewFontFormatCommand, fontFormatActionForCommand,
  SHEET_FONT_SCRIPT_INLINE_COMMAND_IDS } from '../src/features/sheet-workbench/sheet-font-format-command.ts'
import { clearSheetCellStyleProperties, normalizeSheetStyleInput, resolveSheetCellStyle,
  setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { sheetStyleToPublicData } from '../src/features/sheet-workbench/sheet-public-style.ts'
import { clearSheetCellRichTextFonts, setSheetCellRichTextFont, sheetCellFontValues,
  sheetCellRichTextFontValue } from '../src/features/sheet-workbench/sheet-cell-rich-text-style.ts'
import { formatSheetCellRichTextRange, readSheetCellInlineFormats, replaySheetCellInlineFormats } from '../src/features/sheet-workbench/sheet-cell-inline-format.ts'
import { sheetCellBodyFixture } from './fixtures/sheet-image-fixture.js'
import { sheetCellImageToPublicBody } from '../src/features/sheet-images/sheet-image-public.ts'

// Implementation drafts. Runtime acceptance is performed only in the unified validation phase.
const range = (first, last = first, column = 0) => ({ startRow: first, endRow: last, startCol: column, endCol: column })
const scripts = ['baseline', 'subscript', 'superscript']
function sample() {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.calculationMode = 'manual'; sheet.rowCount = 50; sheet.columnCount = 10
  sheet.cells['0:0'] = { ...createCell(0, 0, 'H2O'), richText: [{ id: 'run', text: 'H2O', font: { script: 'superscript', size: 18 }, vendor: { retained: true } }] }
  sheet.cells['1:0'] = { ...createCell(1, 0, 2), formula: '=1+1', dataType: 'formula', cachedDataType: 'number' }
  sheet.cells['2:0'] = createCell(2, 0, 'outside')
  for (let row = 0; row < 3; row++) setSheetCellStyleProperties(sheet.cells[`${row}:0`], { font: { size: 18 } })
  return workbook
}

test('native aliases and fixed BaselineOffset numbers normalize to one canonical script', () => {
  for (const [value, expected] of [[1, 'baseline'], ['normal', 'baseline'], ['none', 'baseline'], [2, 'subscript'], ['sub', 'subscript'], [3, 'superscript'], ['super', 'superscript']]) {
    assert.equal(sheetFontScript(value), expected)
  }
  assert.equal(sheetFontScript(undefined), undefined); assert.equal(sheetFontScript(null), undefined)
  for (const value of [0, 4, '3', 'unexpected', true, {}, []]) assert.throws(() => sheetFontScript(value), TypeError)
  assert.deepEqual(scripts.map(sheetFontScriptPublicValue), [1, 2, 3])
  assert.deepEqual(scripts.map(sheetFontScriptCssValue), ['baseline', 'sub', 'super'])
})

test('public va and native font.script use the same style inheritance and public readback', () => {
  for (const [index, script] of scripts.entries()) {
    const publicStyle = normalizeSheetStyleInput({ va: index + 1, ff: 'Aptos', vendor: 7 })
    const nativeStyle = normalizeSheetStyleInput({ font: { script, family: 'Aptos' } })
    assert.equal(publicStyle.font.script, script); assert.equal(nativeStyle.font.script, script)
    assert.equal(sheetStyleToPublicData(publicStyle).va, index + 1)
  }
  assert.throws(() => normalizeSheetStyleInput({ va: 4 }), TypeError)
  assert.throws(() => normalizeSheetStyleInput({ font: { script: 'other' } }), TypeError)
})

test('cleared script cannot be resurrected from imported public or nested metadata', () => {
  const sourceStyle = { va: 3, font: { script: 'superscript', va: 3, vendorFont: 'keep' }, vendor: 9 }
  const result = sheetStyleToPublicData({ font: {}, metadata: { sourceStyle } })
  assert.equal(result.va, undefined); assert.equal(result.font.script, undefined); assert.equal(result.font.va, undefined)
  assert.equal(result.font.vendorFont, 'keep'); assert.equal(result.vendor, 9)
  assert.equal(sourceStyle.va, 3); assert.equal(sourceStyle.font.script, 'superscript')
})

test('explicit baseline overrides inherited script and clearing it restores inheritance', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0], cell = createCell(0, 0, 'x')
  workbook.defaultStyle = { font: { script: 'superscript', size: 14 } }; sheet.cells['0:0'] = cell
  setSheetCellStyleProperties(cell, { font: { script: 'baseline' } })
  assert.equal(resolveSheetCellStyle(sheet, 0, 0, cell, workbook).font.script, 'baseline')
  assert.equal(clearSheetCellStyleProperties(cell, ['font.script']), true)
  assert.equal(resolveSheetCellStyle(sheet, 0, 0, cell, workbook).font.script, 'superscript')
  assert.equal(resolveSheetCellStyle(sheet, 0, 0, cell, workbook).font.size, 14)
})

test('whole-cell script changes preserve values, formulas, points and unknown rich metadata', () => {
  const workbook = sample(), sheet = workbook.sheets[0], view = toExcelWorkbookView(workbook).sheets[0]
  const before = [sheet.cells['0:0'].value, sheet.cells['1:0'].value, sheet.cells['1:0'].formula]
  for (const action of [{ kind: 'script', value: 'subscript' }, { kind: 'script', value: null }]) {
    assert.equal(applySheetFontFormatCommand(sheet, [range(0, 1)], action), true)
    assert.equal(applySheetViewFontFormatCommand(view, [range(0, 1)], action), true)
  }
  assert.deepEqual([sheet.cells['0:0'].value, sheet.cells['1:0'].value, sheet.cells['1:0'].formula], before)
  assert.deepEqual([0, 1].map(row => sheet.cells[`${row}:0`].style.font.size), [18, 18])
  assert.deepEqual([view.cells.A1.fontScript, view.cells.A2.fontScript], [undefined, undefined])
  assert.deepEqual([view.cells.A1, view.cells.A2].map(cell => sheetCellFontValues(cell, 'script')), [['baseline'], ['baseline']])
  assert.equal(sheet.cells['0:0'].richText[0].id, 'run'); assert.deepEqual(sheet.cells['0:0'].richText[0].vendor, { retained: true })
  assert.equal(sheet.cells['0:0'].richText[0].font.script, undefined)
  assert.equal(sheet.cells['2:0'].style.font.script, undefined)
  const reopened = applyExcelWorkbookView(workbook, { ...toExcelWorkbookView(workbook), sheets: [view] })
  assert.equal(reopened.sheets[0].cells['1:0'].style.font.script, undefined)
  assert.equal(reopened.sheets[0].cells['1:0'].formula, '=1+1')
})

test('mixed script toggles unify eligible cells, skip filtered rows and include manually hidden rows', () => {
  const workbook = sample(), sheet = workbook.sheets[0]
  sheet.autoFilter = { range: range(0, 2), columns: {}, filteredRows: [1] }; sheet.hiddenRows = [2]
  setSheetCellStyleProperties(sheet.cells['1:0'], { font: { script: 'subscript' } })
  const view = toExcelWorkbookView(workbook).sheets[0], targets = [range(0, 2), range(2)]
  for (const target of [sheet, view]) {
    const apply = target === sheet ? applySheetFontFormatCommand : applySheetViewFontFormatCommand
    assert.equal(apply(target, targets, { kind: 'script-toggle', value: 'superscript' }), true)
    assert.equal(apply(target, targets, { kind: 'script-toggle', value: 'superscript' }), true)
  }
  assert.deepEqual([0, 1, 2].map(row => sheet.cells[`${row}:0`].style.font.script), ['baseline', 'subscript', 'baseline'])
  assert.deepEqual(['A1', 'A2', 'A3'].map(key => view.cells[key].fontScript), ['baseline', 'subscript', 'baseline'])
  assert.deepEqual(sheet.hiddenRows, [2])
})

test('invalid scripts and a protected target reject the whole model or view transaction', () => {
  const workbook = sample(), sheet = workbook.sheets[0], view = toExcelWorkbookView(workbook).sheets[0]
  const before = structuredClone(sheet), beforeView = structuredClone(view)
  for (const action of [{ kind: 'script', value: 'invalid' }, { kind: 'script-toggle', value: 'baseline' }]) {
    assert.throws(() => applySheetFontFormatCommand(sheet, [range(0, 1)], action), TypeError)
    assert.throws(() => applySheetViewFontFormatCommand(view, [range(0, 1)], action), TypeError)
    assert.deepEqual(sheet, before); assert.deepEqual(view, beforeView)
  }
  const rule = { id: 'locked', permissionId: 'permission', ranges: [range(1)], ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView' }
  sheet.rangeProtectionRules = [rule]; view.rangeProtectionRules = [structuredClone(rule)]
  for (const target of [sheet, view]) {
    const source = structuredClone(target), apply = target === sheet ? applySheetFontFormatCommand : applySheetViewFontFormatCommand
    assert.throws(() => apply(target, [range(0, 1)], { kind: 'script', value: 'subscript' }, 'guest'), /保护/)
    assert.deepEqual(target, source)
  }
})

test('full-sheet baseline reset remains sparse and repeat reset is a no-op', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  const targets = [{ startRow: 0, endRow: 1_048_575, startCol: 0, endCol: 16_383 }]
  sheet.cells['0:0'] = createCell(0, 0, 'kept'); setSheetCellStyleProperties(sheet.cells['0:0'], { font: { script: 'subscript' } })
  const view = toExcelWorkbookView(workbook).sheets[0]
  for (const target of [sheet, view]) {
    const apply = target === sheet ? applySheetFontFormatCommand : applySheetViewFontFormatCommand
    assert.equal(apply(target, targets, { kind: 'script', value: null }), true)
    assert.equal(apply(target, targets, { kind: 'script', value: null }), false)
    assert.equal(Object.keys(target.cells).length, 1)
  }
})

test('rich script aliases reset without deleting links or unknown nested font fields', () => {
  const runs = [{ text: 'x', va: 3, verticalAlign: 'super', fontScript: 'superscript',
    font: { script: 'superscript', va: 3, vendor: 5 }, hyperlink: '#A1', custom: 9 }]
  const baseline = setSheetCellRichTextFont(runs, 'script', 'baseline').runs[0]
  assert.equal(sheetCellRichTextFontValue(baseline, 'script'), 'baseline')
  assert.equal(baseline.va, undefined); assert.equal(baseline.verticalAlign, undefined); assert.equal(baseline.font.va, undefined)
  assert.equal(baseline.font.vendor, 5); assert.equal(baseline.hyperlink, '#A1')
  const cleared = clearSheetCellRichTextFonts([baseline]).runs[0]
  assert.equal(sheetCellRichTextFontValue(cleared, 'script'), undefined)
  assert.deepEqual(cleared.font, { vendor: 5 }); assert.equal(cleared.custom, 9)
  assert.equal(runs[0].va, 3)
})

test('UTF-16 selected text script splits only the selected interval and retains one source identity', () => {
  const text = 'A👩‍💻2Z', runs = [{ id: 'source-run', text, font: { script: 'baseline' }, hyperlink: '#A1', vendor: 7 }]
  const next = formatSheetCellRichTextRange(runs, text, 1, 6, 'script', 'superscript')
  assert.deepEqual(next.map(run => run.text), ['A', '👩‍💻', '2Z'])
  assert.deepEqual(next.map(run => sheetCellRichTextFontValue(run, 'script')), ['baseline', 'superscript', 'baseline'])
  assert.equal(next.filter(run => run.id === 'source-run').length, 1)
  assert.ok(next.every(run => run.hyperlink === '#A1' && run.vendor === 7))
  assert.equal(formatSheetCellRichTextRange(runs, text, 2, 3, 'script', 'subscript'), undefined)
  assert.equal(runs[0].font.script, 'baseline')
})

test('collapsed script formatting follows typing, donor selection and draft replay', () => {
  const cell = { value: 'H2O', rawValue: 'H2O', fontScript: 'baseline', richText: [{ text: 'H2O', font: { script: 'baseline' } }] }
  const trace = { version: 1, sessionId: 'script-session', source: 'H2O', operations: [{ start: 2, end: 2, text: '3', deletedText: '' }] }
  const formats = [{ at: 0, input: 'H2O', start: 2, end: 2, field: 'script', value: 'subscript' }]
  const replay = replaySheetCellInlineFormats(cell, trace, readSheetCellInlineFormats(formats, trace), { numberFormat: 'General' })
  assert.equal(replay.cell.value, 'H23O'); assert.equal(replay.typing.font.script, 'subscript')
  assert.deepEqual(sheetCellFontValues(replay.cell, 'script', { start: 2, end: 3 }), ['subscript'])
  const undone = replaySheetCellInlineFormats(cell, { ...trace, operations: [] }, [], { numberFormat: 'General' })
  assert.equal(undone.cell.value, 'H2O'); assert.deepEqual(sheetCellFontValues(undone.cell, 'script'), ['baseline'])
  assert.throws(() => readSheetCellInlineFormats([{ ...formats[0], value: 'invalid' }], trace), TypeError)
})

test('fixed editor-only command aliases remain distinguishable from local whole-cell toggles', () => {
  assert.deepEqual(SHEET_FONT_SCRIPT_INLINE_COMMAND_IDS, ['sheet.command.set-range-subscript', 'sheet.command.set-range-superscript'])
  assert.deepEqual(fontFormatActionForCommand('sheet.command.set-range-subscript'), { kind: 'script-toggle', value: 'subscript' })
  assert.deepEqual(fontFormatActionForCommand('sheet.command.toggle-superscript', false), { kind: 'script', value: 'baseline' })
  assert.deepEqual(fontFormatActionForCommand('sheet.command.set-font-script', 3), { kind: 'script', value: 'superscript' })
})

test('ordered cell-body style writes script va without losing image positions or source extensions', () => {
  const cell = sheetCellBodyFixture(), previous = sheetCellImageToPublicBody(cell)
  cell.richText = setSheetCellRichTextFont(cell.richText, 'script', 'subscript').runs
  const body = sheetCellImageToPublicBody(cell)
  assert.deepEqual(body.body.textRuns.map(({ st, ed, ts }) => [st, ed, ts.va]), [
    [0, 1, 2], [1, 2, undefined], [2, 3, 2], [3, 4, 2], [4, 5, undefined], [5, 6, 2],
  ])
  const imageSlots = runs => runs.filter(run => body.body.dataStream[run.st] === '\u0008')
  assert.deepEqual(imageSlots(body.body.textRuns), imageSlots(previous.body.textRuns))
  assert.equal(body.body.dataStream, previous.body.dataStream)
  assert.deepEqual(body.body.customBlocks, previous.body.customBlocks); assert.deepEqual(body.drawingsOrder, previous.drawingsOrder)
  assert.equal(body.body.textRuns[0].ts.customFont, 7)
})
