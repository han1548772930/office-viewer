// Deferred pure-data contracts for the fixed 1.6.3 dialog parser and defaults.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentChartUiStarterBinding, documentChartUiStarterData, documentChartUiValueFields, parseDocumentChartUiTableText } from '../src/features/document/charts/document-chart-ui.ts'

test('the default column matrix matches the shipped Docs insert dialog', () => {
  assert.deepEqual(documentChartUiStarterData('column'), { fields: ['Category', 'Value'], records: [['A', 12], ['B', 18], ['C', 9]] })
})

test('TSV takes precedence over CSV and preserves quoted commas, booleans and nulls', () => {
  const data = parseDocumentChartUiTableText(' Label\tValue\tFlag\r\n"A,B"\t12\tTRUE\r\nC\t-.5\tfalse\r\nD\t\t')
  assert.deepEqual(data.fields, ['Label', 'Value', 'Flag'])
  assert.deepEqual(data.records, [['A,B', 12, true], ['C', -.5, false], ['D', null, null]])
})

test('CSV handles escaped quotes, formula commas, trimmed scalars and equal-width rows', () => {
  const data = parseDocumentChartUiTableText('Label,Value,Other\n"A""B",=SUM(2,3),\n C , 18 \n,,\nD,9,true,extra')
  assert.deepEqual(data.fields, ['Label', 'Value', 'Other', ''])
  assert.deepEqual(data.records, [['A"B', '=SUM(2,3)', null, null], ['C', 18, null, null], ['D', 9, true, 'extra']])
  assert.deepEqual(data.cells, { '1:1': { formula: '=SUM(2,3)' } })
})

test('empty text remains an editable draft and never becomes invented chart data', () => {
  assert.deepEqual(parseDocumentChartUiTableText(' \r\n\t '), { fields: [''], records: [] })
})

test('formula-only value columns stay selected until the existing calculation service supplies caches', () => {
  const data = parseDocumentChartUiTableText('Category,Amount,Text\nA,=SUM(2,3),word\nB,=SUM(5,7),value')
  assert.deepEqual(documentChartUiValueFields(data), [1])
  assert.deepEqual(documentChartUiValueFields(parseDocumentChartUiTableText('Value\n=SUM(1,2)')), [0])
  assert.deepEqual(documentChartUiValueFields(parseDocumentChartUiTableText('Category,Value\nA,0')), [1])
})

test('special starter matrices keep the shipped numeric sample observations', () => {
  assert.deepEqual(documentChartUiStarterData('candlestick').records, [[1, 10, 14, 8, 12], [2, 12, 15, 9, 10], [3, 11, 13, 9, 11]])
  assert.deepEqual(documentChartUiStarterData('histogram').records, [[1], [2], [2], [3], [5], [8]])
  assert.deepEqual(documentChartUiStarterData('sunburst').records, [[1, 1, 32], [1, 2, 18], [2, '', 14], [3, 1, 16], [3, 2, 10]])
  assert.deepEqual(documentChartUiStarterData('gauge').records, [[1, 72]])
  assert.deepEqual(documentChartUiStarterData('chord').records, [[1, 2, 18], [2, 3, 12], [3, 4, 8], [4, 1, 6], [2, 4, 5]])
})

test('special starters use the fixed locale keys while ordinary and treemap headers remain authored', () => {
  const labels = { 'docs-chart-ui.common.category': '类别', 'docs-chart-ui.candlestick.open': '开盘', 'docs-chart-ui.candlestick.high': '最高',
    'docs-chart-ui.candlestick.low': '最低', 'docs-chart-ui.candlestick.close': '收盘', 'docs-chart-ui.common.valueField': '数值字段',
    'docs-chart-ui.sunburst.hierarchy': '层级', 'docs-chart-ui.common.value': '数值', 'docs-chart-ui.common.label': '标签',
    'docs-chart-ui.chord.source': '来源', 'docs-chart-ui.chord.target': '目标' }
  const translate = (key, fallback) => labels[key] ?? fallback
  assert.deepEqual(documentChartUiStarterData('candlestick', translate).fields, ['类别', '开盘', '最高', '最低', '收盘'])
  assert.deepEqual(documentChartUiStarterData('histogram', translate).fields, ['数值字段'])
  assert.deepEqual(documentChartUiStarterData('sunburst', translate).fields, ['层级 1', '层级 2', '数值'])
  assert.deepEqual(documentChartUiStarterData('gauge', translate).fields, ['标签', '数值'])
  assert.deepEqual(documentChartUiStarterData('chord', translate).fields, ['来源', '目标', '数值'])
  assert.deepEqual(documentChartUiStarterData('column', translate).fields, ['Category', 'Value'])
  assert.deepEqual(documentChartUiStarterData('treemap', translate).fields, ['A', 'B', 'C'])
  assert.deepEqual(documentChartUiStarterData('histogram').fields, ['Value field'])
})

test('starter mappings keep numeric hierarchy names and chord endpoints out of measures', () => {
  for (const type of ['treemap', 'sunburst']) {
    const binding = documentChartUiStarterBinding(type, documentChartUiStarterData(type))
    assert.deepEqual(binding.valueFields, [2])
    assert.deepEqual(binding.options.mapping.hierarchyIndexes, [0, 1])
  }
  const chord = documentChartUiStarterBinding('chord', documentChartUiStarterData('chord'))
  assert.deepEqual(chord.valueFields, [2])
  assert.deepEqual(chord.options.mapping.chord, { sourceIndex: 0, targetIndex: 1, valueIndex: 2 })
  const candle = documentChartUiStarterBinding('candlestick', documentChartUiStarterData('candlestick'))
  assert.deepEqual(candle.options.mapping.candlestick, { openIndex: 1, highIndex: 2, lowIndex: 3, closeIndex: 4 })
  assert.deepEqual(documentChartUiStarterBinding('gauge', documentChartUiStarterData('gauge')).options.mapping.gauge,
    { labelIndex: 0, valueIndex: 1 })
  assert.deepEqual(documentChartUiStarterBinding('histogram', documentChartUiStarterData('histogram')).valueFields, [0])
})
