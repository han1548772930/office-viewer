// Drafts only: run together with final model, browser and native-file checks.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView, applyExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { visibleSheetMenuEntries } from '../src/features/sheet-workbench/sheet-workbench.ts'

const copy = value => JSON.parse(JSON.stringify(value))
function fixture() {
  const workbook = createBlankWorkbook(); workbook.id = 'hidden-view-book'; workbook.calculationMode = 'manual'
  workbook.sheets = ['visible', 'hidden', 'very-hidden'].map((id, index) => ({ ...createBlankSheet(id), id,
    rowCount: 20, columnCount: 10, visible: index === 0,
    ...(index ? { metadata: { hiddenState: index, retained: `source-${id}` } } : {}) }))
  workbook.activeSheetId = 'visible'
  workbook.sheets[2].cells['0:0'] = createCell(0, 0, 'Private content')
  return workbook
}

test('hidden and veryHidden states survive a JSON view and reconstruction into a new model', () => {
  const source = fixture(), view = copy(toExcelWorkbookView(source, 'zh-CN'))
  assert.deepEqual(view.sheets.map(sheet => [sheet.visible, sheet.hiddenState]), [[true, 0], [false, 1], [false, 2]])
  const rebuilt = applyExcelWorkbookView({ ...createBlankWorkbook(), id: source.id, calculationMode: 'manual' }, view, 'zh-CN')
  assert.equal(rebuilt.sheets[1].metadata.hiddenState, 1); assert.equal(rebuilt.sheets[2].metadata.hiddenState, 2)
  assert.equal(rebuilt.sheets[2].cells['0:0'].value, 'Private content'); assert.equal(rebuilt.sheets[2].visible, false)
  assert.deepEqual(visibleSheetMenuEntries(toExcelWorkbookView(rebuilt, 'zh-CN').sheets, 'visible').map(sheet => sheet.id), ['visible', 'hidden'])
})

test('metadata-only native hidden states are projected as hidden even when visible was omitted', () => {
  const source = fixture(); delete source.sheets[1].visible; delete source.sheets[2].visible
  source.sheets[1].metadata.hiddenState = 'hidden'; source.sheets[2].metadata.hiddenState = 'veryHidden'
  const view = toExcelWorkbookView(source, 'zh-CN')
  assert.deepEqual(view.sheets.slice(1).map(sheet => [sheet.visible, sheet.hiddenState]), [[false, 1], [false, 2]])
  const rebuilt = applyExcelWorkbookView(source, copy(view), 'zh-CN')
  assert.deepEqual(rebuilt.sheets.slice(1).map(sheet => [sheet.visible, sheet.metadata.hiddenState]), [[false, 1], [false, 2]])
  assert.equal(rebuilt.sheets[2].metadata.retained, 'source-very-hidden')
})

test('explicit visible patches retain their existing priority over a stale hiddenState view field', () => {
  const source = fixture(), view = toExcelWorkbookView(source, 'zh-CN')
  view.sheets[2].visible = true
  const shown = applyExcelWorkbookView(source, view, 'zh-CN')
  assert.equal(shown.sheets[2].visible, true); assert.equal(shown.sheets[2].metadata.hiddenState, 0)
  const next = toExcelWorkbookView(shown, 'zh-CN'); next.sheets[0].visible = false
  const hidden = applyExcelWorkbookView(shown, next, 'zh-CN')
  assert.equal(hidden.sheets[0].visible, false); assert.equal(hidden.sheets[0].metadata.hiddenState, 1)
})

test('legacy boolean-only views preserve an existing veryHidden distinction and omitted state', () => {
  const source = fixture(), view = toExcelWorkbookView(source, 'zh-CN')
  delete view.sheets[2].hiddenState
  const retained = applyExcelWorkbookView(source, view, 'zh-CN')
  assert.equal(retained.sheets[2].metadata.hiddenState, 2); assert.equal(retained.sheets[2].visible, false)
  delete view.sheets[2].visible
  const omitted = applyExcelWorkbookView(source, view, 'zh-CN')
  assert.equal(omitted.sheets[2].metadata.hiddenState, 2); assert.equal(omitted.sheets[2].visible, false)
})

test('hiddenState-only view fields can restore both hidden variants without an original worksheet', () => {
  const source = fixture(), view = copy(toExcelWorkbookView(source, 'zh-CN'))
  for (const sheet of view.sheets) delete sheet.visible
  const rebuilt = applyExcelWorkbookView({ ...createBlankWorkbook(), id: source.id }, view, 'zh-CN')
  assert.deepEqual(rebuilt.sheets.map(sheet => sheet.visible), [true, false, false])
  assert.deepEqual(rebuilt.sheets.slice(1).map(sheet => sheet.metadata.hiddenState), [1, 2])
})

test('an ordinary visible sheet does not gain hiddenState metadata during a no-change view conversion', () => {
  const source = fixture(), before = copy(source), view = toExcelWorkbookView(source, 'zh-CN')
  const rebuilt = applyExcelWorkbookView(source, view, 'zh-CN')
  assert.equal(rebuilt.sheets[0].metadata?.hiddenState, undefined)
  assert.deepEqual(source, before)
})

for (const invalid of [-1, 3, 1.5, 'veryHidden', null, false]) test(`invalid view hiddenState ${String(invalid)} is refused without changing the source`, () => {
  const source = fixture(), before = copy(source), view = toExcelWorkbookView(source, 'zh-CN')
  view.sheets[2].hiddenState = invalid
  assert.throws(() => applyExcelWorkbookView(source, view, 'zh-CN'), /隐藏状态无效/)
  assert.deepEqual(source, before)
})
