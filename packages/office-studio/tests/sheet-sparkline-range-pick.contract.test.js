import assert from 'node:assert/strict'
import { test } from 'vitest'
import { SparklineRangeField, sparklinePickAddress, sparklinePickedText, sparklinePickGuides, sparklineRangeRows, setSparklineRangeRow, sparklineRangeRowsText } from '../src/features/sparkline/sheet-sparkline-range-pick.ts'

function setup() {
  const sheet = { id: 'data', name: 'Sales', mergedRanges: [] }
  const studio = { activeWorkbookId: 'w', currentUserId: 'me', editor: { state: { activeKind: 'workbook' }, history: { captureSavepoint: () => ({ generation: 9 }) } },
    getWorkbookRevision: () => 4, getWorkbookModel: () => ({ activeSheetId: 'data', sheets: [sheet] }),
    assertCanViewWorksheet() {}, assertCanViewRange() {}, assertCanEditRange() {} }
  return { sheet, studio, owner: { studio, target: { workbookId: 'w', sheetId: 'data' }, revision: 4, historyGeneration: 9, userId: 'me' } }
}
const hit = { startRow: 1, endRow: 1, startColumn: 1, endColumn: 4 }

test('a single-cell target pick replaces the original ranges and Ctrl appends without changing the source', () => {
  const { owner } = setup()
  const draft = { sourceText: 'B2:E2; B1:E1', targetText: 'I1:I1; I3:I3' }
  const field = SparklineRangeField.Target
  for (const row of [1, 2]) {
    const address = sparklinePickAddress(owner, field, { startRow: row, endRow: row, startColumn: 8, endColumn: 8 }, false)
    assert.equal(address, `I${row + 1}`)
    draft[field] = sparklinePickedText(draft[field], address, row === 2)
  }
  assert.deepEqual(draft, { sourceText: 'B2:E2; B1:E1', targetText: 'I2; I3' })
  assert.deepEqual(sparklineRangeRows(field, draft[field], false).rows, ['I2', 'I3'])
})

test('sparkline source and position have distinct access and single-item constraints', () => {
  const { owner, studio } = setup()
  assert.equal(sparklinePickAddress(owner, 'sourceText', hit, true), 'B2:E2')
  assert.equal(sparklinePickAddress(owner, 'sourceText', { ...hit, endRow: 3 }, true), undefined)
  assert.equal(sparklinePickAddress(owner, 'targetText', hit, true), undefined)
  assert.equal(sparklinePickAddress(owner, 'targetText', { ...hit, endColumn: 1 }, true), 'B2')
  studio.assertCanEditRange = () => { throw Error('protected') }
  assert.equal(sparklinePickAddress(owner, 'targetText', hit, false), undefined)
  assert.equal(sparklinePickAddress(owner, 'sourceText', hit, false), 'B2:E2')
  studio.currentUserId = 'other'
  assert.equal(sparklinePickAddress(owner, 'sourceText', hit, false), undefined)
})

test('sparkline guides skip other sheets, names, invalid bounds and unreadable merged cells', () => {
  const { owner, sheet, studio } = setup()
  const source = "Trend; 'Other, Q1'!B1:E1; Sales!$B$2:$E$2"
  assert.equal(sparklinePickedText(source, 'B3:E3', true), `${source}; B3:E3`)
  assert.equal(sparklinePickedText(source, 'B3:E3', false), 'B3:E3')
  assert.deepEqual(sparklinePickGuides(owner, 'sourceText', source), [{ source: 2, range: hit }])
  assert.equal(sparklinePickAddress(owner, 'sourceText', { ...hit, endColumn: 16384 }, false), undefined)
  sheet.mergedRanges.push({ startCol: 4, endCol: 6, startRow: 1, endRow: 1 })
  assert.equal(sparklinePickAddress(owner, 'sourceText', hit, false), 'B2:G2')
  studio.assertCanViewRange = (_unit, _sheet, range) => { if (range.endCol > 4) throw Error('hidden') }
  assert.deepEqual(sparklinePickGuides(owner, 'sourceText', source), [])
})

test('range rows preserve quoted commas, replace only the active area and deduplicate additive picks', () => {
  const editor = sparklineRangeRows('sourceText', "'Data, O''Neil'!$B$1:$E$1; B2:E2", false)
  assert.deepEqual(editor.rows, ["'Data, O''Neil'!$B$1:$E$1", 'B2:E2'])
  const changed = setSparklineRangeRow({ ...editor, active: 1 }, 'B3:E3', false)
  assert.equal(sparklineRangeRowsText(changed), "'Data, O''Neil'!$B$1:$E$1; B3:E3")
  const more = setSparklineRangeRow(changed, 'B4:E4', true)
  assert.equal(more.active, 2)
  assert.deepEqual(setSparklineRangeRow(more, 'B3:E3', true), { ...more, active: 1 })
  assert.equal(editor.rows[1], 'B2:E2')
  const broken = sparklineRangeRows('sourceText', "'Data, O", false)
  assert.deepEqual(broken.rows, ["'Data, O"]); assert.throws(() => sparklineRangeRowsText(broken))
})

test('single item selectors reject matrices, multiple sources and non-cell destinations before writeback', () => {
  assert.throws(() => sparklineRangeRowsText(sparklineRangeRows('sourceText', 'A1:C2', true)))
  assert.throws(() => sparklineRangeRowsText(sparklineRangeRows('sourceText', 'A1:C1; A2:C2', true)))
  assert.throws(() => sparklineRangeRowsText(sparklineRangeRows('targetText', 'I1:I2', true)))
  const target = sparklineRangeRows('targetText', 'I1', true)
  assert.equal(sparklineRangeRowsText(setSparklineRangeRow(target, 'I2', true)), 'I2')
  assert.equal(sparklineRangeRowsText({ ...target, item: false, rows: ['I1', '', 'I3'] }), 'I1; I3')
})
