import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSpreadsheetCellPaint } from '../../src/rendering/spreadsheet/scene.ts'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { prepareConditionalFormatStatistics } from '../../src/features/conditional-formatting/conditional-format-statistics.ts'

const viewport = { width: 180, height: 130, scrollLeft: 0, scrollTop: 0, zoom: 1 }
const fill = '#b73ce1'
const rule = (type, fields = {}) => ({ id: 'cf', type, formula1: '', priority: 1, operator: 'greaterThan', style: { fill },
  ranges: [{ startRow: 0, endRow: 1000, startCol: 0, endCol: 0 }], ...fields })
const sheet = (rules, cells = {}) => ({ id: 'sheet', name: 'Sheet', cells, conditionalFormats: rules,
  rowCount: 1001, columnCount: 2, defaultColumnWidth: 80, defaultRowHeight: 24 })
const coloredRows = paint => paint.background.commands.filter(command => command.kind === 'rect' && command.fill === fill).map(command => command.y)

test('Canvas uses prepared full-range values while scrolling without scanning offscreen cells', async () => {
  const source = sheet([rule('average')], { A1: { rawValue: 1 }, A2: { rawValue: 8 }, A3: { rawValue: 10 }, A1000: { rawValue: 1 } })
  const prepared = await prepareConditionalFormatStatistics(source, { documentId: 'book', modelRevision: 0,
    signal: new AbortController().signal, assertCurrent() {}, canViewCell: () => true, yieldTask: async () => {},
    compute: () => ({ submit(task, context) {
      assert.equal(task.params.operation, 'moments')
      assert.deepEqual([...task.left], [1, 8, 10, 1])
      return { promise: Promise.resolve({ documentId: context.documentId, modelRevision: context.modelRevision,
        output: { kind: 'formulaNumeric', status: 0, values: new Float64Array([4, 20, 5, 1, 10, 66, 0, 0]) }, metrics: {} }) }
    } }) })
  const geometry = new SpreadsheetGeometry(source)
  Object.defineProperty(source.cells, 'A1000', { enumerable: true, get() { throw new Error('paint read offscreen statistics') } })
  for (const scrollTop of [0, 24, 48]) {
    const view = { ...viewport, scrollTop }, paint = createSpreadsheetCellPaint(geometry, view, { conditionalFormatScopes: prepared.read })
    assert.ok(coloredRows(paint).length > 0)
  }
})

test('pending scope rules do not invent visual thresholds from the current cell', () => {
  const color = rule('colorScale', { config: { thresholds: [{ value: { type: 'min' }, color: fill }, { value: { type: 'max' }, color: '#ffffff' }] } })
  const source = sheet([color], { A1: { rawValue: 5 } }), geometry = new SpreadsheetGeometry(source)
  assert.deepEqual(coloredRows(createSpreadsheetCellPaint(geometry, viewport, { conditionalFormatScopes: () => undefined })), [])
})

test('one expression session preserves relative anchors, dependent formulas and access filtering', () => {
  const condition = rule('expression', { formula1: '=B1>5', ranges: [{ startRow: 0, endRow: 2, startCol: 0, endCol: 0 }] })
  const source = sheet([condition], { A1: { rawValue: 1 }, A2: { rawValue: 1 }, A3: { rawValue: 1 },
    B1: { rawValue: 2, formula: '=1+1' }, B2: { rawValue: 8, formula: '=B1*4' }, B3: { rawValue: 9 } })
  const geometry = new SpreadsheetGeometry(source)
  const paint = createSpreadsheetCellPaint(geometry, viewport, { canViewCell: (row, column) => !(row === 2 && column === 1) })
  assert.deepEqual(coloredRows(paint), [geometry.cellRect(1, 0, viewport).y])
  assert.equal(source.cells.B2.formula, '=B1*4')
})
