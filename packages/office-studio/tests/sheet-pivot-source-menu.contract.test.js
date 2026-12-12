import assert from 'node:assert/strict'
import { test } from 'vitest'
import { addSheetPivotTablePanelSourceField, sheetPivotDimension, sheetPivotHiddenFilter,
  sheetPivotTablePanelSourceChecked } from '../src/features/pivot/services/sheet-pivot-table-panel-draft.ts'

const field = { sourceFieldId: 'price', sourceColumn: 2, fieldName: 'Price', aggregation: 'sum' }
test('a source menu creates a dimension beside measures then moves just that dimension', () => {
  const draft = { fields: [{ ...field, fieldId: 'sum', area: 'value' }], options: { valuePosition: 'column' } }
  assert.equal(sheetPivotDimension(draft.fields, field), undefined)
  addSheetPivotTablePanelSourceField(draft, 'sum', 'row', () => 'axis')
  addSheetPivotTablePanelSourceField(draft, 'sum', 'column', () => assert.fail('do not duplicate the axis'))
  assert.deepEqual(draft.fields.map(item => [item.fieldId, item.area]), [['sum', 'value'], ['axis', 'column']])
  assert.equal(sheetPivotDimension(draft.fields, field).fieldId, 'axis')
  assert.equal(sheetPivotDimension(draft.fields, { ...field, sourceFieldId: 'another' }), undefined)
})
test('a hidden source is unchecked and offers a clear operation only for an active filter', () => {
  const hidden = { ...field, fieldId: 'axis', area: 'hidden' }
  assert.equal(sheetPivotTablePanelSourceChecked({ fields: [hidden] }, 'axis'), false)
  assert.equal(sheetPivotHiddenFilter({ ...hidden, recordSelection: { mode: 'all' } }), false)
  assert.equal(sheetPivotHiddenFilter({ ...hidden, selectedItems: [] }), true)
  assert.equal(sheetPivotHiddenFilter({ ...hidden, recordSelection: { mode: 'include', values: [] } }), true)
  assert.equal(sheetPivotHiddenFilter({ ...hidden, area: 'row', selectedItems: [] }), false)
})
