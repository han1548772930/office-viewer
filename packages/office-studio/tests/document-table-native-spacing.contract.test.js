import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizePreviousTableCellProperties, normalizeDocumentTable, normalizePreviousTableProperties, normalizePreviousTableRowProperties } from '../src/parser/documentTables.ts'
import { documentTableBorderDefaults, documentTableRowSpacing, documentTableCellMargin } from '../src/features/document/model/document-table-style.ts'
import { importedDocumentTableFormats } from '../src/parser/document-native-table-formats.ts'
import { documentTableGrid } from '../src/features/document/model/document-table-grid.ts'
import { validateDocumentTableFormatRevision, documentTableCellFormatSnapshot, restoreDocumentTableFormat, documentTableFormatSnapshot, documentTableRowFormatSnapshot, applyDocumentTableFormat } from '../src/features/document/model/document-table-format-revisions.ts'

const properties = tag => ({ version: 1, namespaces: { w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' }, propertiesXml: `<w:${tag}/>` })
function tableInput() {
  return {
    details: { rowCount: 3, columnCount: 1, columnWidths: [100], style: { cellSpacingTwips: 90 },
      nativeTableProperties: { version: 1, nativeProperties: properties('tblPr'), cellSpacingTwips: 45,
        rows: [{ cellSpacingTwips: 0, nativeProperties: properties('trPr'), tableExceptions: { cellSpacingTwips: 15 } },
          { tableExceptions: { nativeProperties: properties('tblPrEx'), cellSpacingTwips: 30,
            borders: { insideH: { type: 'dashed', sizeEighthPt: 12, color: '123456' } } } }, {}] } },
    children: [0, 1, 2].map(rowIndex => ({ type: 'table_cell', details: { rowIndex, columnIndex: 0 }, children: [] })),
  }
}
const read = input => normalizeDocumentTable(input, 'spacing', () => assert.fail('empty cells have no paragraph DTO'))

test('native table, exception and direct spacing resolve independently, including zero', () => {
  const table = read(tableInput())
  assert.deepEqual(table.rows.map((_, row) => documentTableRowSpacing(table, row)), [0, 2, 3])
  assert.equal(table.style.nativeProperties.baseline.tblCellSpacing, 3)
  assert.equal(table.rows[0].style.nativeProperties.baseline.tblCellSpacing, 0)
  assert.equal(table.rows[1].style.nativeTableExceptions.baseline.tblCellSpacing, 2)
  assert.deepEqual(Object.keys(table.rows[1].borderDefaults), ['insideHorizontal'])
  assert.equal(documentTableBorderDefaults(table, 1).insideHorizontal.width, 2)
  assert.equal(documentTableBorderDefaults(table, 1).insideHorizontal.style, 'dash')
  assert.equal(documentTableRowFormatSnapshot(table, 0).cellSpacing, 0)
  const before = normalizePreviousTableProperties({ cellSpacingTwips: 75 }, table)
  assert.equal(applyDocumentTableFormat(table.style, documentTableFormatSnapshot(before)).cellSpacing, 5)
  assert.equal(normalizePreviousTableRowProperties({ cellSpacingTwips: 0 }, false).cellSpacing, 0)
})

test('legacy twips are read only without a direct source measurement', () => {
  const input = tableInput(), native = input.details.nativeTableProperties
  delete native.cellSpacingTwips
  assert.equal(read(input).style.cellSpacing, 6)
  native.cellSpacingTwips = null
  assert.equal(read(input).style.cellSpacing, undefined)
  for (const value of [-1, 0.5, 2147483648, '30']) {
    native.cellSpacingTwips = value
    assert.throws(() => read(input), RangeError)
  }
})


test('row style beats row exception and direct table spacing, clearing direct table spacing reveals its base', () => {
  const input = tableInput(), native = input.details.nativeTableProperties
  native.styleSpacing = { tableTwips: 120, rowTwips: 60 }
  const table = read(input)
  assert.deepEqual(table.rows.map((_, i) => documentTableRowSpacing(table, i)), [0, 4, 4])
  delete native.styleSpacing.rowTwips
  const result = read(input)
  assert.deepEqual(result.rows.map((_, i) => documentTableRowSpacing(result, i)), [0, 2, 3])
  delete result.style.cellSpacing
  assert.equal(documentTableRowSpacing(result, 2), 8)
  delete native.cellSpacingTwips
  const inherited = read(input)
  assert.equal(inherited.style.cellSpacing, undefined)
  assert.equal(inherited.style.nativeProperties.baseline.tblCellSpacing, null)
  assert.equal(documentTableRowSpacing(inherited, 2), 8)
  assert.equal(documentTableFormatSnapshot(inherited.style).inheritedCellSpacing, undefined)
})


test('sparse tcMar keeps direct zero while omitted edges follow later table changes', () => {
  const input = tableInput()
  input.details.style.cellMargin = { top: 1, right: 2, bottom: 3, left: 4 }
  input.details.nativeTableProperties.rows[0].cells = [{ columnIndex: 0,
    directMarginTwips: { rightTwips: 0, bottomTwips: 60 }, nativeProperties: properties('tcPr') }]
  const table = read(input), cell = table.rows[0].cells[0]
  assert.deepEqual(cell.style.marginSides, ['right', 'bottom'])
  assert.deepEqual(cell.style.nativeProperties.baseline.tcMar, [null, 0, 4, null])
  assert.deepEqual(documentTableCellMargin(table, cell), { top: 1, right: 0, bottom: 4, left: 4 })
  table.style.cellMargin = { top: 10, right: 20, bottom: 30, left: 40 }
  assert.deepEqual(documentTableCellMargin(table, cell), { top: 10, right: 0, bottom: 4, left: 40 })
})


test('native percentage points take precedence over legacy twips and sparse columns retain zero versus absent', () => {
  const input = tableInput()
  input.details.style.preferredWidth = { type: 'pct', value: 37.5 }
  input.details.style.widthTwips = 2500
  input.details.nativeTableProperties.sparseGridTwips = [null]
  input.children[0].details.style = { preferredWidth: { type: 'dxa', value: 450 } }
  const table = read(input)
  assert.equal(table.style.width, undefined)
  assert.deepEqual(table.style.preferredWidth, { type: 'pct', value: 37.5 })
  assert.deepEqual(table.style.nativeGridTwips, [null])
  assert.deepEqual(table.rows[0].cells[0].style.preferredWidth, { type: 'dxa', value: 450 })
  input.details.nativeTableProperties.sparseGridTwips = [0]
  assert.deepEqual(read(input).style.nativeGridTwips, [0])
  input.details.style.preferredWidth = { type: 'pct', value: -2 }
  assert.throws(() => read(input), RangeError)
})


test('grid revision import keeps the current percentage and restores absent width only from a proven matching source', () => {
  const input = tableInput()
  input.details.style.preferredWidth = { type: 'pct', value: 60 }
  const table = read(input)
  const ref = { partName: 'word/document.xml', story: 'body', nodeId: 'tbl-1', offsetEncoding: 'utf-16' }
  const properties = { before: [{ name: 'w:gridCol' }], after: [{ name: 'w:gridCol', attributes: { 'w:w': '1500' } }] }
  const revision = { id: 'proof', sourceId: '7', scope: 'table_grid', kind: 'formatting', sourceRefs: [ref], properties }
  const gridFormatRevision = { version: 1, sourceId: '7', properties, prior: { columnWidthsTwips: [null] } }
  const block = { type: 'table', id: 'width-proof', runs: [], metadata: { table, sourceRefs: [ref],
    source: { details: { nativeTableProperties: { gridFormatRevision } } } } }
  const model = { blocks: [block] }
  const entry = importedDocumentTableFormats(model, [revision]).get(revision)
  assert.deepEqual(entry.change.before.nativeGridTwips, [null])
  assert.deepEqual(entry.change.before.preferredWidth, { type: 'pct', value: 60 })
  assert.equal(entry.change.before.width, undefined)
  assert.equal(table.style.nativeGridTwips, undefined)
  restoreDocumentTableFormat({ block, table, grid: documentTableGrid(table) }, entry.change)
  assert.deepEqual(table.style.nativeGridTwips, [null])
  assert.equal(table.style.preferredWidth.value, 60)
  gridFormatRevision.prior.columnWidthsTwips = [-1]
  assert.equal(importedDocumentTableFormats(model, [revision]).size, 0)
})


test('table width and grid rejections are independent in both orders', () => {
  for (const tableFirst of [true, false]) {
    const input = tableInput()
    input.details.style.preferredWidth = { type: 'dxa', value: 1500 }
    const table = read(input), block = { metadata: { table } }
    const before = normalizePreviousTableProperties({ style: { preferredWidth: { type: 'pct', value: 75 } }, nativeProperties: properties('tblPr') }, table)
    const tableChange = { scope: 'table', before: documentTableFormatSnapshot(before) }
    const gridChange = { scope: 'grid', before: { columnWidths: [90], preferredWidth: table.style.preferredWidth } }
    const owner = { table, block, grid: documentTableGrid(table) }
    restoreDocumentTableFormat(owner, tableFirst ? tableChange : gridChange)
    assert.equal(table.columnWidths[0], tableFirst ? 100 : 90)
    assert.equal(table.style.preferredWidth.type, tableFirst ? 'pct' : 'dxa')
    restoreDocumentTableFormat(owner, tableFirst ? gridChange : tableChange)
    assert.equal(table.columnWidths[0], 90)
    assert.deepEqual(table.style.preferredWidth, { type: 'pct', value: 75 })
    assert.equal(table.style.width, undefined)
  }
})


test('cell-width revision can restore tcW without touching the logical column widths', () => {
  const input = tableInput(), table = read(input), grid = documentTableGrid(table)
  const owner = grid.anchors[0]
  const prior = normalizePreviousTableCellProperties({ style: { preferredWidth: { type: 'pct', value: 45 } },
    nativeProperties: properties('tcPr') }, table, owner)
  const snapshot = documentTableCellFormatSnapshot(prior)
  restoreDocumentTableFormat({ table, grid, block: { metadata: {} }, cell: owner.cell }, { scope: 'cell', before: snapshot })
  assert.deepEqual(owner.cell.style.preferredWidth, { type: 'pct', value: 45 })
  assert.deepEqual(table.columnWidths, [100])
  assert.equal(owner.cell.style.nativeProperties.baseline.tcW, 1500)
  assert.deepEqual(owner.cell.style.nativeProperties.baseline.preferredWidth, snapshot.preferredWidth)
})

test('native cell direction and revision are independent of vertical alignment and custom attributes', () => {
  const input = tableInput()
  input.details.nativeTableProperties.rows[0].cells = [{ columnIndex: 0, directTextDirection: 'tbRlV', nativeProperties: properties('tcPr') }]
  const table = read(input), grid = documentTableGrid(table), owner = grid.anchors[0]
  assert.equal(owner.cell.style.textDirection, 'tbRlV')
  assert.equal(owner.cell.style.nativeProperties.baseline.textDirection, 'tbRlV')
  owner.cell.style.selectedDropdownOptionId = 'keep'
  const prior = normalizePreviousTableCellProperties({ style: { verticalAlign: 'bottom' }, directTextDirection: 'btLr',
    nativeProperties: properties('tcPr') }, table, owner)
  const change = { scope: 'cell', before: documentTableCellFormatSnapshot(prior), id: 'r', tableId: 'spacing',
    cellId: owner.cell.id, rowId: table.rows[0].id, kind: 'formatting', author: 'A' }
  validateDocumentTableFormatRevision(change)
  restoreDocumentTableFormat({ table, grid, block: { metadata: {} }, cell: owner.cell }, change)
  assert.equal(owner.cell.style.textDirection, 'btLr')
  assert.equal(owner.cell.style.verticalAlign, 'bottom')
  assert.equal(owner.cell.style.selectedDropdownOptionId, 'keep')
  for (const textDirection of ['rotate', 90, false, []]) {
    assert.throws(() => normalizePreviousTableCellProperties({ style: { textDirection } }, table, owner), TypeError)
    assert.throws(() => validateDocumentTableFormatRevision({ ...change, before: { textDirection } }), TypeError)
  }
})

test('cell text flags preserve explicit off through source baseline and revision rejection', () => {
  const input = tableInput()
  const directCellFlags = { noWrap: false, tcFitText: true, tcHideMark: true }
  input.details.nativeTableProperties.rows[0].cells = [{ columnIndex: 0, directCellFlags, nativeProperties: properties('tcPr') }]
  const table = read(input), grid = documentTableGrid(table), owner = grid.anchors[0]
  assert.equal(owner.cell.style.nativeProperties.baseline.hideMark, true)
  assert.equal(owner.cell.style.nativeProperties.baseline.noWrap, false)
  assert.equal(owner.cell.style.tcFitText, true)
  const before = normalizePreviousTableCellProperties({ directCellFlags: { tcHideMark: false, noWrap: true },
    nativeProperties: properties('tcPr') }, table, owner)
  restoreDocumentTableFormat({ table, grid, block: { metadata: {} }, cell: owner.cell }, { scope: 'cell', before: documentTableCellFormatSnapshot(before) })
  assert.equal(owner.cell.style.noWrap, true)
  assert.equal(owner.cell.style.tcHideMark, false)
  assert.equal(owner.cell.style.tcFitText, undefined)
  assert.equal(owner.cell.style.nativeProperties.baseline.tcFitText, null)
  assert.throws(() => normalizePreviousTableCellProperties({ directCellFlags: { noWrap: 'off' } }, table, owner), TypeError)
})
