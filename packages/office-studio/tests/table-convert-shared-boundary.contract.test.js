import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { evaluateFormula } from '../src/features/formula/formula-engine.ts'
import { convertFormulaTableReferencesToRanges } from '../src/features/formula/formula-table-to-range.ts'
import { renameFormulaTableReferences } from '../src/features/formula/formula-table-rename.ts'
import { convertWorkbookTableReferencesToRanges } from '../src/features/sheet-workbench/sheet-table-convert-resources.ts'

// Drafts for the unified verification phase. No business modules are executed now.
function fixture() {
  const model = createBlankWorkbook(); model.id = 'table-convert-shared'; model.calculationMode = 'manual'
  const data = createBlankSheet("O'Brien 数据"), report = createBlankSheet('Report'); data.id = 'data'; report.id = 'report'
  model.sheets = [data, report]; model.activeSheetId = data.id
  model.tables = [{ id: 'orders', name: 'Orders', sheetId: data.id, range: { startRow: 1, endRow: 4, startCol: 1, endCol: 3 },
    columns: ['A', 'B', 'C'].map((name, index) => ({ id: `field-${name}`, name, officeColumnId: index + 1 })),
    showHeaderRow: true, showTotalsRow: false, styleName: 'table-default-0' }]
  for (let row = 2; row <= 4; row++) for (let col = 1; col <= 3; col++) data.cells[`${row}:${col}`] = createCell(row, col, row * 10 + col)
  return { model, data, report, table: model.tables[0] }
}
const convert = (formula, state, extra = {}) => convertFormulaTableReferencesToRanges(formula, state.model, state.table,
  { sheetId: state.data.id, row: 3, column: 2, implicit: true, ...extra })

test('explicit, bare and implicit table references become quoted absolute A1 while strings functions and foreign sources stay text', () => {
  const state = fixture(), source = '=SUM(Orders [A])+Orders+[@B]+Orders(1)+"Orders[A]"+Other[Orders]+[B]!Orders[A]+\'[Book.xlsx]Data\'!Orders[A]'
  assert.equal(convert(source, state), '=SUM(\'O\'\'Brien 数据\'!$B$3:$B$5)+\'O\'\'Brien 数据\'!$B$3:$D$5+\'O\'\'Brien 数据\'!$C$4+Orders(1)+"Orders[A]"+Other[Orders]+[B]!Orders[A]+\'[Book.xlsx]Data\'!Orders[A]')
  assert.equal(renameFormulaTableReferences('=Orders [A]+[@A]+"Orders[A]"', 'Orders', 'Revenue', () => true, true), '=Revenue [A]+[@A]+"Orders[A]"')
  assert.equal(renameFormulaTableReferences('=Orders [A]+[@A]', 'Orders', undefined, () => true, true), '=#REF!+#REF!')
})

test('headers data all column intervals and row-local references use the existing real table footprint', () => {
  const state = fixture()
  assert.equal(convert('=Orders[#Headers]', state), "='O''Brien 数据'!$B$2:$D$2")
  assert.equal(convert('=Orders[[#All],[A]:[C]]', state), "='O''Brien 数据'!$B$2:$D$5")
  assert.equal(convert('=Orders[#Totals]', state), '=#REF!')
  assert.equal(convert('=Orders[@B]', state, { row: 0 }), '=#REF!')
  assert.equal(convert('=Orders[Unknown]', state), '=#REF!')
})

test('caller-row templates stay dynamic references and out-of-table rows remain REF rather than INDEX row zero', () => {
  const state = fixture(), original = '=SUM(Orders[@B])', converted = convert(original, state, { dynamicThisRow: true })
  assert.ok(converted.includes('INDEX(')); assert.ok(converted.includes('ROW()>=3')); assert.ok(converted.includes('ROW()<=5'))
  const candidate = cloneModel(state.model); candidate.tables = []
  for (const row of [0, 1, 2, 3, 4, 5]) {
    assert.deepEqual(evaluateFormula(converted, candidate, state.data.id, { formulaCell: { row, column: 0 } }),
      evaluateFormula(original, state.model, state.data.id, { formulaCell: { row, column: 0 } }))
  }
})

test('same-name scope shadowing protects bare names while explicit table selectors remain owned by the table', () => {
  const state = fixture(); state.report.metadata = { localDefinedNames: [{ name: 'Orders', refersTo: '=5' }] }
  assert.equal(convert('=Orders+SUM(Orders[A])', state, { sheetId: state.report.id, implicit: false }), "=Orders+SUM('O''Brien 数据'!$B$3:$B$5)")
  assert.equal(convert('=Report!Orders[A]+Report!Orders', state), '=#REF!+Report!Orders')
})

test('every modeled owner and valid formula marker is rewritten before the target identity is removed', () => {
  const state = fixture(), { model, data, report, table } = state
  data.cells['3:2'].formula = '=[@A]*2'; data.cells['3:2'].metadata = { nativeFormula: { type: 'array', formula: '=[@A]*2' },
    tableCalculatedColumn: { tableId: table.id, columnId: 'field-B', formula: '=[@A]*2' } }
  report.cells['0:0'] = createCell(0, 0, null); report.cells['0:0'].formula = '=SUM(Orders[A])'
  report.cells['0:0'].metadata = { chartDependencyFormulaSource: { version: 1, formula: '=SUM(Orders[A])', date1904: true, dateResult: false } }
  report.metadata = { chartDependencyImport: { formulaAliases: { sheets: {}, names: {}, tables: { original: 'Orders' } } } }
  model.metadata = { definedNames: [{ name: 'Total', refersTo: '=SUM(Orders[A])', formulaOrRefString: '=SUM(Orders[A])' }] }
  data.conditionalFormats = [{ id: 'cf', type: 'expression', formula1: '=[@A]>20', ranges: [{ startRow: 2, endRow: 4, startCol: 1, endCol: 3 }], priority: 1, stopIfTrue: false, style: { fill: '#ff0000' } }]
  data.dataValidations = [{ id: 'dv', type: 'list', formula1: 'Orders[A],Other', allowBlank: true, ranges: [{ startRow: 2, endRow: 4, startCol: 1, endCol: 3 }] }]
  data.cells['0:0'] = createCell(0, 0, null); data.cells['0:0'].sparkline = { type: 'line', sourceRange: 'Orders[A]', color: '#123456' }
  const before = cloneModel(model), candidate = cloneModel(model); convertWorkbookTableReferencesToRanges(candidate, model, table.id)
  assert.deepEqual(candidate.tables, []); assert.equal(candidate.sheets[0].cells['3:2'].formula, "='O''Brien 数据'!$B$4*2")
  assert.equal(candidate.sheets[0].cells['3:2'].metadata.nativeFormula.formula, candidate.sheets[0].cells['3:2'].formula)
  assert.equal(candidate.sheets[0].cells['3:2'].metadata.tableCalculatedColumn, undefined)
  assert.equal(candidate.sheets[1].cells['0:0'].metadata.chartDependencyFormulaSource.formula, candidate.sheets[1].cells['0:0'].formula)
  assert.equal(candidate.metadata.definedNames[0].refersTo, "=SUM('O''Brien 数据'!$B$3:$B$5)")
  assert.ok(candidate.sheets[0].conditionalFormats[0].formula1.includes('INDEX('))
  assert.equal(candidate.sheets[0].dataValidations[0].formula1, 'Orders[A],Other')
  assert.equal(candidate.sheets[0].cells['0:0'].sparkline.sourceRange, "'O''Brien 数据'!$B$3:$B$5")
  assert.equal(candidate.sheets[1].metadata.chartDependencyImport.formulaAliases.tables.original, '#REF!'); assert.deepEqual(model, before)
})

test('table-bound caches disappear while static chart and pivot source ranges keep their authored geometry', () => {
  const state = fixture(), { model, table, data } = state
  model.slicerCaches = [{ id: 'cache', unitId: model.id, type: 'slicer', source: { kind: 'table', subUnitId: data.id, tableId: table.id, columnId: 'field-A' }, revision: 0 }]
  model.charts = [{ id: 'static', sheetId: data.id, type: 'bar', source: { range: { ...table.range }, orientation: 'columns' }, revision: 0 }]
  const candidate = cloneModel(model); convertWorkbookTableReferencesToRanges(candidate, model, table.id)
  assert.deepEqual(candidate.slicerCaches, []); assert.deepEqual(candidate.charts, model.charts)
  assert.deepEqual(candidate.sheets[0].cells, model.sheets[0].cells)
})

test('noncontiguous native selectors and ambiguous implicit names fail before authoritative content can be lost', () => {
  const state = fixture(); state.table.showTotalsRow = true
  assert.throws(() => convert('=SUM(Orders[[#Headers],[#Totals],[A]])', state), /TABLE_CONVERT_UNION_REQUIRED/)
  assert.throws(() => convert('=SUM(Orders[[A],[C]])', state), /TABLE_CONVERT_UNION_REQUIRED/)
  state.model.metadata = { definedNames: [{ name: 'Caller', refersTo: '=[@A]' }] }
  const before = cloneModel(state.model), candidate = cloneModel(state.model)
  assert.throws(() => convertWorkbookTableReferencesToRanges(candidate, state.model, state.table.id), /TABLE_CONVERT_CONTEXT_REQUIRED/)
  assert.deepEqual(candidate, before); assert.deepEqual(state.model, before)
})

test('a cross-boundary implicit rule is not split into different statistical scopes or frozen to one table', () => {
  const state = fixture(); state.data.conditionalFormats = [{ id: 'cf', type: 'expression', formula1: '=[@A]>0',
    ranges: [{ startRow: 0, endRow: 7, startCol: 0, endCol: 5 }], priority: 1, stopIfTrue: false, style: { fill: '#ff0000' } }]
  const before = cloneModel(state.model)
  const candidate = { ...state.model }
  assert.throws(() => convertWorkbookTableReferencesToRanges(candidate, state.model, state.table.id), /TABLE_CONVERT_CONTEXT_REQUIRED/)
  assert.deepEqual(candidate, before); assert.deepEqual(state.model, before)
})
