import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetContextMenuItems } from '../src/components/spreadsheet/sheet-context-menu.ts'
import { sheetTableContextSelection, sheetTableSettingsTarget } from '../src/features/sheet-tables/sheet-table-context-selection.ts'

const table = { target: { unitId: 'u', sheetId: 's', tableId: 'orders', expectedRevision: 10, host: 'workbench' },
  startRow: 2, endRow: 7, startCol: 2, endCol: 4, firstDataRow: 3, lastDataRow: 6, canEditRows: true, canEditColumns: true, canEdit: true }
const area = { startRow: 3, endRow: 5, startColumn: 3, endColumn: 4 }
function menu(selectedRanges, extra = {}) {
  const hit = { kind: 'cell', row: selectedRanges[0].startRow, column: selectedRanges[0].startColumn, key: 'D4' }
  return createSheetContextMenuItems(hit, { sheetId: 's', table: { ...table, ...extra }, selectedRanges, rowCount: 100, columnCount: 16,
    canDeleteRow: true, canDeleteColumn: true, frozen: false, hasHiddenRows: false, hasHiddenColumns: false }).filter(item => item.id.startsWith('sheet.table.context-'))
}
test('table context only accepts one contained rectangle and preserves absolute selection widths', () => {
  assert.equal(sheetTableContextSelection(table, []), undefined)
  assert.deepEqual(menu([area, area]), [])
  assert.deepEqual(menu([{ ...area, startColumn: 1 }]), [])
  assert.equal(sheetTableContextSelection(table, [{ ...area, startRow: 6 }]), undefined)
  const [insert, remove] = menu([area])
  assert.deepEqual(insert.children.slice(0, 2).map(item => item.label), ['插入表格行', '插入表格列'])
  assert.deepEqual(remove.children.map(item => item.label), ['删除表格行', '删除表格列'])
  assert.deepEqual(insert.children[1].params, { ...table.target, index: 3, count: 2 })
  assert.deepEqual(remove.children[1].params, insert.children[1].params)
  assert.deepEqual(insert.children[2].params, { ...table.target, index: 6, count: 3 })
})
test('table header and totals hide row actions, keeping the column permissions and last-column guard', () => {
  for (const row of [2, 7]) {
    const [insert, remove] = menu([{ ...area, startRow: row, endRow: row }], { canEditColumns: false })
    assert.deepEqual(insert.children.map(item => item.id), ['table-column-left', 'table-column-right'])
    assert.deepEqual(remove.children.map(item => item.id), ['table-remove-columns'])
    assert.ok([...insert.children, ...remove.children].every(item => item.disabled))
  }
  const [, remove] = menu([{ ...area, startColumn: 2 }])
  assert.equal(remove.children[1].disabled, true)
  const [headerless] = menu([{ ...area, startRow: 2 }], { firstDataRow: 2 })
  assert.equal(headerless.children[0].id, 'table-row-before')
})


test('table settings context rejects stale user, sheet, history, revision and ambiguous targets', () => {
  const owner = { unitId: 'u', sheetId: 's', revision: 10, history: 2, userId: 'editor' }
  const params = { ...table.target, expectedUserId: 'editor', expectedHistoryGeneration: 2 }
  assert.equal(sheetTableSettingsTarget(params, owner), 'orders')
  assert.equal(sheetTableSettingsTarget({ ...params, sheetId: undefined, subUnitId: 's' }, owner), 'orders')
  for (const change of [{ tableId: '' }, { unitId: 'new' }, { sheetId: 'other' }, { subUnitId: 'other' },
    { expectedHistoryGeneration: 1 }, { expectedUserId: 'owner' }, { expectedRevision: 11 }]) {
    assert.equal(sheetTableSettingsTarget({ ...params, ...change }, owner), undefined)
  }
})
