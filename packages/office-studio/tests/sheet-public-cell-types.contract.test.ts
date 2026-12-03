import { expect, test } from 'vitest'
import { cellFromApi, workbookFromInput } from '../src/api/model-utils.ts'
import { workbookToPublicSnapshot } from '../src/api/workbook-snapshot.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'

test('public snapshots preserve scalar and formula cache types beside styled cell bodies', () => {
  const workbook = createBlankWorkbook()
  workbook.id = 'typed-public-cells'; workbook.calculationMode = 'manual'
  const sheet = workbook.sheets[0]!
  const cells = [createCell(0, 0, .25), createCell(0, 1, false), createCell(0, 2, 7),
    createCell(0, 3, false), createCell(0, 4, '00123'), createCell(0, 5, '#DIV/0!')]
  cells[0]!.richText = [{ text: '0.25', font: { script: 'superscript' } }]
  cells[2]!.formula = '=1+6'; cells[2]!.dataType = 'formula'
  cells[3]!.formula = '=1=2'; cells[3]!.dataType = 'formula'; cells[3]!.cachedDataType = 'boolean'
  cells[4]!.dataType = 'force_string'
  cells[5]!.formula = '=1/0'; cells[5]!.dataType = 'formula'; cells[5]!.cachedDataType = 'error'
  for (const cell of cells) sheet.cells[`0:${cell.col}`] = cell
  const before = structuredClone(workbook), snapshot = workbookToPublicSnapshot(workbook)
  const publicCells = snapshot.sheets[sheet.id]!.cellData['0']!
  expect(cells.map(cell => publicCells[cell.col]!.t)).toEqual([2, 3, 2, 3, 4, 1])
  expect(publicCells[0]!.p!.body!.dataStream).toBe('0.25\r\n')
  const reopened = workbookFromInput(snapshot).sheets[0]!
  expect(cells.map(cell => reopened.cells[`0:${cell.col}`]!.value)).toEqual(cells.map(cell => cell.value))
  expect(cells.map(cell => reopened.cells[`0:${cell.col}`]!.formula)).toEqual(cells.map(cell => cell.formula))
  expect(reopened.cells['0:2']!.cachedDataType).toBe('number')
  expect(reopened.cells['0:3']!.cachedDataType).toBe('boolean')
  expect(reopened.cells['0:4']!.dataType).toBe('force_string')
  expect(reopened.cells['0:5']!.cachedDataType).toBe('error')
  expect(workbook).toEqual(before)
})

test('declared public text and force-string cells retain leading zeros', () => {
  expect(cellFromApi(0, 0, { v: '00123', t: 1 }).value).toBe('00123')
  const forced = cellFromApi(0, 0, { v: '00123', t: 4 })
  expect(forced.value).toBe('00123'); expect(forced.dataType).toBe('force_string')
  expect(cellFromApi(0, 0, { v: '00123', t: 2 }).value).toBe(123)
})

test('Office error author types survive the STRING projection without reclassifying literal text', () => {
  const error = cellFromApi(0, 0, { v: '#N/A', t: 1, dataType: 'error' })
  expect(error.value).toBe('#N/A'); expect(error.dataType).toBe('error')
  const literal = cellFromApi(0, 0, { v: '#N/A', t: 1, dataType: 'text' })
  expect(literal.dataType).toBe('text')
  const formula = cellFromApi(0, 0, { v: '#N/A', f: '=NA()', t: 1, cachedDataType: 'error' })
  expect(formula.dataType).toBe('formula'); expect(formula.cachedDataType).toBe('error')
  for (const input of [
    { v: '#N/A', f: '=NA()', t: 2, cachedDataType: 'error' },
    { v: '#N/A', f: '=NA()', t: 4, cachedDataType: 'error' },
    { v: 7, f: '=NA()', t: 1, cachedDataType: 'error' },
    { v: '#N/A', t: 1, dataType: {} },
  ]) expect(() => cellFromApi(0, 0, input)).toThrow(TypeError)
})

test('a preserved cell body cannot populate a missing formula cache or replace its formula type', () => {
  const body = { body: { dataStream: 'old display\r\n', textRuns: [{ st: 0, ed: 11, ts: { bl: 1 } }] } }
  const cell = cellFromApi(0, 0, { v: null, f: '=A1+1', t: 1, cachedDataType: null, p: body })
  expect(cell.value).toBeNull(); expect(cell.cachedDataType).toBeNull()
  expect(cell.formula).toBe('=A1+1'); expect(cell.dataType).toBe('formula')
  expect(cell.display).toBe('=A1+1'); expect(cell.richText).toBeUndefined()
  expect(cell.metadata?.publicBody).toEqual(body)
})
