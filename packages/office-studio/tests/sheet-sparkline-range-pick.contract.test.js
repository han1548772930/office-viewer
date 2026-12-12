import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sparklinePickAddress, sparklinePickedText, sparklinePickGuides } from '../src/features/sparkline/sheet-sparkline-range-pick.ts'

function setup() {
  const sheet = { id: 'data', name: 'Sales', mergedRanges: [] }
  const studio = { activeWorkbookId: 'w', currentUserId: 'me', editor: { state: { activeKind: 'workbook' }, history: { captureSavepoint: () => ({ generation: 9 }) } },
    getWorkbookRevision: () => 4, getWorkbookModel: () => ({ activeSheetId: 'data', sheets: [sheet] }),
    assertCanViewWorksheet() {}, assertCanViewRange() {}, assertCanEditRange() {} }
  return { sheet, studio, owner: { studio, target: { workbookId: 'w', sheetId: 'data' }, revision: 4, historyGeneration: 9, userId: 'me' } }
}
const hit = { startRow: 1, endRow: 1, startColumn: 1, endColumn: 4 }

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
