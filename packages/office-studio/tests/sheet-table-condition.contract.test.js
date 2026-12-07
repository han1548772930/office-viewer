import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { compileSheetTableCondition, normalizeSheetTableConditionInfo, sheetTableDateOperandSerial, sheetTableConditionNumber,
  TABLE_DATE_COMPARISONS, TABLE_DATE_RELATIVE_COMPARISONS, TABLE_NUMBER_COMPARISONS, TABLE_STRING_COMPARISONS } from '../src/features/sheet-tables/sheet-table-condition.ts'
import { sheetTableConditionDraft, sheetTableConditionInfoFromDraft } from '../src/features/sheet-tables/sheet-table-condition-draft.ts'
import { refreshSheetTableFilter, sheetTableAutoFilterRange, sheetTableDataRows, sheetTableFilterSource } from '../src/features/sheet-tables/sheet-table-filter.ts'
import { readDataPanelValues } from '../src/features/sheet-sort-filter/sheet-data-panel-state.ts'

// Implementation drafts only. No business test, browser or build has been executed.
const number = (compareType, expectedValue) => ({ conditionType: 'number', compareType, ...(expectedValue === undefined ? {} : { expectedValue }) })
const date = (compareType, expectedValue, anchorTime) => ({ conditionType: 'date', compareType,
  ...(expectedValue === undefined ? {} : { expectedValue }), ...(anchorTime === undefined ? {} : { anchorTime }) })
function sample(values, date1904 = false) {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = 'table-conditions'; model.activeSheetId = sheet.id = 'data'; model.calculationMode = 'manual'; model.date1904 = date1904
  sheet.rowCount = values.length + 20; sheet.columnCount = 10; sheet.cells['0:0'] = createCell(0, 0, 'Value')
  values.forEach((value, index) => { if (value !== undefined) sheet.cells[`${index + 1}:0`] = { ...createCell(index + 1, 0, value), metadata: {} } })
  sheet.cells[`${values.length + 1}:0`] = createCell(values.length + 1, 0, 999999)
  model.tables = [{ id: 'data-table', sheetId: sheet.id, name: 'DataTable', range: { startRow: 0, endRow: values.length + 1, startCol: 0, endCol: 0 },
    columns: [{ id: 'value', name: 'Value' }], showHeaderRow: true, showTotalsRow: true, styleName: 'TableStyleMedium2' }]
  const table = model.tables[0], context = { sheet, workbook: model, range: sheetTableAutoFilterRange(table), column: 0, dataRows: sheetTableDataRows(table) }
  return { model, sheet, table, context, matches(info, now) { const predicate = compileSheetTableCondition(info, { ...context, now }); return values.flatMap((_value, index) => predicate(sheet.cells[`${index + 1}:0`]) ? [index] : []) } }
}

test('the complete condition enum normalizes without storing Date instances, aggregate operands or UI quarter/month aliases', () => {
  assert.deepEqual(TABLE_STRING_COMPARISONS, ['equal', 'notEqual', 'contains', 'notContains', 'startsWith', 'notStartsWith', 'endsWith', 'notEndsWith']); assert.deepEqual(TABLE_NUMBER_COMPARISONS, ['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'between', 'notBetween', 'above', 'below', 'topN', 'bottomN', 'topPercent', 'bottomPercent'])
  assert.equal(TABLE_DATE_RELATIVE_COMPARISONS.length, 16); assert.equal(TABLE_DATE_COMPARISONS.length, 40)
  for (const compareType of TABLE_DATE_COMPARISONS) {
    const expected = ['between', 'notBetween'].includes(compareType) ? ['2026-01-01', '2026-01-31']
      : ['equal', 'notEqual', 'after', 'afterOrEqual', 'before', 'beforeOrEqual'].includes(compareType) ? '2026-01-01' : undefined
    assert.equal(normalizeSheetTableConditionInfo(date(compareType, expected)).compareType, compareType)
  }
  assert.deepEqual(normalizeSheetTableConditionInfo(date('quarter', 'q3')), date('q3'))
  assert.deepEqual(normalizeSheetTableConditionInfo(date('month', 'm12')), date('m12'))
  assert.deepEqual(normalizeSheetTableConditionInfo(number('above', 0)), number('above'))
  const input = new Date(2026, 0, 1, 12, 34, 56, 789), normalized = normalizeSheetTableConditionInfo(date('equal', input))
  assert.equal(normalized.expectedValue, '2026-01-01T12:34:56.789'); assert.equal(input.getHours(), 12)
})

test('conditions reject unknown fields, invalid operands/dates, sparse children, cycles, depth/node and UTF8 budget overflow before mutation', () => {
  const invalid = [number('topN', 0), number('topN', 1.5), number('topN', 1048577), number('equal', NaN), number('between', [1]),
    number('equal', '5'), date('equal', '2026-02-30'), date('equal', '2026-01-01 12:00:00'), date('equal', '1900-02-29T00:00Z'),
    date('equal', '2026-01-01T25:00'), date('today', '2026-01-01'), date('today', undefined, Infinity),
    { conditionType: 'logic', compareType: 'equal', expectedValue: [number('equal', 1), number('equal', 2)] },
    { conditionType: 'logic', compareType: 'and', expectedValue: new Array(2) },
    { conditionType: 'string', compareType: 'equal', expectedValue: '汉'.repeat(349526) },
    { ...number('equal', 1), unexpected: true }]
  let deep = number('equal', 1)
  for (let index = 0; index < 9; index++) deep = { conditionType: 'logic', compareType: 'and', expectedValue: [deep, number('equal', 1)] }
  invalid.push(deep)
  const cycle = { conditionType: 'logic', compareType: 'or', expectedValue: [] }; cycle.expectedValue = [cycle, number('equal', 1)]; invalid.push(cycle)
  const wide = { conditionType: 'logic', compareType: 'or', expectedValue: Array.from({ length: 16 }, () => ({ conditionType: 'logic', compareType: 'and', expectedValue: Array.from({ length: 16 }, () => number('equal', 1)) })) }
  invalid.push(wide)
  for (const info of invalid) assert.throws(() => normalizeSheetTableConditionInfo(info))
})

test('public numeric coercion preserves missing/null/body/boolean/text distinctions and reversed numeric boundaries', () => {
  const state = sample([0, '2', true, null, '', 'bad', undefined])
  state.sheet.cells['4:0'].metadata.publicTableValueNull = true
  assert.deepEqual(state.matches(number('equal', 0)), [0, 3, 4])
  assert.deepEqual(state.matches(number('equal', 1)), [2])
  assert.deepEqual(state.matches(number('between', [2, 1])), [1, 2])
  assert.deepEqual(state.matches(number('lessThanOrEqual', 0)), [0, 3, 4, 6])
  assert.deepEqual(state.matches(number('notEqual', 0)), [1, 2, 5, 6])
  state.sheet.cells['4:0'].metadata.publicTableValueMissing = true
  assert.ok(Number.isNaN(sheetTableConditionNumber(state.sheet.cells['4:0'])))
  state.sheet.cells['4:0'].value = 2; assert.equal(sheetTableConditionNumber(state.sheet.cells['4:0']), 2)
  state.sheet.cells['4:0'].metadata.publicBody = { body: { dataStream: '2\r\n' } }
  assert.equal(sheetTableConditionNumber(state.sheet.cells['4:0']), null)
})

test('string comparisons use public text, wildcard rules, booleans, rich bodies and errors without typed-rank comparisons', () => {
  const state = sample([123, '123', true, '#N/A', null, null, 'ignored', ''])
  state.sheet.cells['4:0'].dataType = 'e'; state.sheet.cells['6:0'].metadata.publicTableValueMissing = true
  state.sheet.cells['7:0'].metadata.publicBody = { body: { dataStream: 'Body\r\n' } }
  const text = (compareType, expectedValue) => ({ conditionType: 'string', compareType, expectedValue })
  assert.deepEqual(state.matches(text('equal', '12?')), [0, 1])
  assert.deepEqual(state.matches(text('equal', 'tr?e')), [2])
  assert.deepEqual(state.matches(text('contains', '#n/')), [3])
  assert.deepEqual(state.matches(text('equal', 'null')), [4])
  assert.deepEqual(state.matches(text('equal', 'undefined')), [5])
  assert.deepEqual(state.matches(text('startsWith', 'bo')), [6])
  assert.deepEqual(state.matches(text('endsWith', 'dy')), [6])
  assert.deepEqual(state.matches(text('equal', '')), [7])
})

test('averages and top-N use all data rows, ignore hidden/other-column narrowing, exclude totals/nonfinite inputs and include ties', () => {
  const state = sample([90, 80, 80, 10, 'bad', undefined])
  state.sheet.hiddenRows = [1]; state.sheet.autoFilter = { range: state.context.range, columns: { 0: { kind: 'values', selectedItems: [10] } }, filteredRows: [1, 2, 3] }
  assert.deepEqual(state.matches(number('above')), [0, 1, 2]); assert.deepEqual(state.matches(number('below')), [3])
  assert.deepEqual(state.matches(number('topN', 2)), [0, 1, 2])
  state.table.autoFilter = { range: state.context.range, columns: { 0: { kind: 'tableCondition', filterInfo: number('topN', 2) } }, filteredRows: [] }
  refreshSheetTableFilter(state.sheet, state.table, state.model)
  assert.deepEqual(state.table.autoFilter.filteredRows, [4, 5, 6])
  state.sheet.cells['1:0'].value = 5; state.sheet.cells['4:0'].value = 100
  refreshSheetTableFilter(state.sheet, state.table, state.model)
  assert.deepEqual(state.table.autoFilter.filteredRows, [1, 5, 6])
  const empty = sample(['bad', undefined]); assert.deepEqual(empty.matches(number('above')), []); assert.deepEqual(empty.matches(number('topN', 2)), [])
})

test('ISO comparison keeps negative thresholds, offsets, fractions and the 1900/1904 epochs without Date-object persistence', () => {
  assert.equal(sheetTableDateOperandSerial('1900-01-00'), 0); assert.equal(sheetTableDateOperandSerial('1900-02-29'), 60)
  assert.equal(sheetTableDateOperandSerial('1904-01-01', true), 0)
  assert.ok(sheetTableDateOperandSerial('0001-01-01') < -600000)
  assert.equal(sheetTableDateOperandSerial('2026-01-01T08:00:00+08:00'), sheetTableDateOperandSerial('2026-01-01T00:00:00Z'))
  const precise = sheetTableDateOperandSerial('2026-01-01T00:00:00.123456789Z')
  assert.equal(precise, sheetTableDateOperandSerial('2026-01-01') + 0.123456789 / 86400)
  assert.equal(precise, sheetTableDateOperandSerial('2026-01-01T08:00:00.123456789+08:00'))
  assert.ok(precise > sheetTableDateOperandSerial('2026-01-01T00:00:00.123Z'))
  const state = sample([0, 59, 60, 61, 61.5])
  assert.deepEqual(state.matches(date('equal', '1900-02-29')), [2])
  assert.deepEqual(state.matches(date('between', ['1900-03-01', '1900-03-01T12:00:00'])), [3, 4])
  assert.deepEqual(state.matches(date('between', ['1900-03-01', '1900-01-01'])), [])
  assert.deepEqual(state.matches(date('after', '1899-01-01')), [0, 1, 2, 3, 4])
  const later = sample([0, 0.5, 1], true)
  assert.deepEqual(later.matches(date('equal', '1904-01-01')), [0])
  assert.deepEqual(later.matches(date('after', '1903-12-31')), [0, 1, 2])
})

test('all sixteen relative dates use a single local anchor, Monday weeks, calendar boundaries and exclusive year-to-date end', () => {
  const anchor = new Date(2026, 0, 31, 12).getTime(), points = ['2026-01-31', '2026-01-30', '2026-02-01', '2026-01-26', '2026-01-25', '2026-02-02',
    '2025-12-15', '2026-02-15', '2026-04-01', '2025-01-01', '2027-01-01', '2026-01-31T12:00:00', '2026-01-31T18:00:00']
  const state = sample(points.map(value => sheetTableDateOperandSerial(value)))
  const expected = { today: [0, 11, 12], yesterday: [1], tomorrow: [2], thisWeek: [0, 1, 2, 3, 11, 12], lastWeek: [4], nextWeek: [5],
    thisMonth: [0, 1, 3, 4, 11, 12], lastMonth: [6], nextMonth: [2, 5, 7], thisQuarter: [0, 1, 2, 3, 4, 5, 7, 11, 12], lastQuarter: [6], nextQuarter: [8],
    thisYear: [0, 1, 2, 3, 4, 5, 7, 8, 11, 12], lastYear: [6, 9], nextYear: [10], yearToDate: [0, 1, 3, 4] }
  for (const operator of TABLE_DATE_RELATIVE_COMPARISONS) assert.deepEqual(state.matches(date(operator, undefined, anchor), anchor + 86400000 * 400), expected[operator], operator)
  assert.deepEqual(state.matches(date('today'), anchor), expected.today)
  assert.deepEqual(state.matches(date('today'), new Date(2026, 1, 1, 12).getTime()), [2])
  const zeroDate = new Date(0), iso = `${zeroDate.getFullYear()}-${String(zeroDate.getMonth() + 1).padStart(2, '0')}-${String(zeroDate.getDate()).padStart(2, '0')}`
  assert.deepEqual(sample([sheetTableDateOperandSerial(iso)]).matches(date('today', undefined, 0), anchor), [0])
})

test('all year-independent month and quarter conditions retain every year and normalize UI aliases', () => {
  const state = sample(['2024-01-01', '2026-01-15', '2026-03-31', '2026-04-01', '2026-12-31'].map(value => sheetTableDateOperandSerial(value)))
  assert.deepEqual(state.matches(date('q1')), [0, 1, 2]); assert.deepEqual(state.matches(date('quarter', 'q2')), [3])
  assert.deepEqual(state.matches(date('m1')), [0, 1]); assert.deepEqual(state.matches(date('month', 'm12')), [4])
})

test('bounded mixed AND/OR trees compile real leaves with shared aggregate context rather than returning true', () => {
  const state = sample([10, 30, 50, '50', 'bad'])
  const info = { conditionType: 'logic', compareType: 'and', expectedValue: [number('above'), {
    conditionType: 'logic', compareType: 'or', expectedValue: [number('greaterThan', 40), { conditionType: 'string', compareType: 'equal', expectedValue: '3?' }] }] }
  assert.deepEqual(state.matches(info), [2, 3])
  const before = cloneModel(info); compileSheetTableCondition(info, state.context); assert.deepEqual(info, before)
})

test('condition drafts retain invalid edits until apply and roundtrip nested groups, fixed anchors and compatibility dates', () => {
  const info = { conditionType: 'logic', compareType: 'or', expectedValue: [date('equal', '1900-02-29'), date('today', undefined, 0), number('topN', 2)] }
  const draft = sheetTableConditionDraft(info)
  assert.equal(draft.children[0].dateInput, 'iso'); assert.equal(draft.children[1].anchor, 'fixed')
  assert.deepEqual(sheetTableConditionInfoFromDraft(draft), info)
  draft.children[2].first = '-'; assert.throws(() => sheetTableConditionInfoFromDraft(draft)); assert.equal(draft.children[2].first, '-')
})

let server, api
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
function host(values, date1904) {
  const prepared = sample(values, date1904), studio = new api.OfficeStudio({ workbook: prepared.model }), book = api.FOffice.newAPI(studio).getActiveWorkbook()
  return { studio, book, sheet: book.getActiveSheet(), table: book.getActiveSheet().getTableById('data-table'), model: () => studio.getWorkbookModel(prepared.model.id),
    history: () => { const h = studio.editor.history.units[prepared.model.id]; return { undo: h.undo.length, redo: h.redo.length } } }
}

test('public condition API commits one typed rule with undo/redo and native snapshot reopening preserving dynamic identity', () => {
  const state = host([90, 80, 80, 10])
  try {
    const before = state.history()
    state.table.setCondition('value', number('topN', 2))
    assert.equal(state.history().undo, before.undo + 1); assert.deepEqual(state.table.getAutoFilter().filteredRows, [4])
    assert.deepEqual(state.table.getAutoFilter().columns[0], { kind: 'tableCondition', filterInfo: number('topN', 2) })
    state.book.undo(); assert.equal(state.table.getAutoFilter(), undefined)
    state.book.redo(); assert.equal(state.table.getAutoFilter().columns[0].filterInfo.compareType, 'topN')
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'conditions-reopened' }, false)
    assert.deepEqual(reopened.tables[0].autoFilter.columns[0].filterInfo, number('topN', 2))
    state.sheet.getRange('A5').setValue(100); const history = state.history(); state.table.reapplyFilter()
    assert.deepEqual(state.table.getAutoFilter().filteredRows, [2, 3]); assert.deepEqual(state.history(), history)
  } finally { state.studio.dispose() }
})

test('public Date input is canonicalized before cloning and conditions narrow candidates without being overwritten by worksheet state', () => {
  const values = ['2026-01-01', '2026-01-02', '2026-02-01'].map(value => sheetTableDateOperandSerial(value)), state = host(values)
  try {
    const input = new Date(2026, 0, 2)
    state.table.setCondition(0, date('afterOrEqual', input))
    assert.deepEqual(state.table.getAutoFilter().filteredRows, [1])
    assert.equal(state.table.getAutoFilter().columns[0].filterInfo.expectedValue, '2026-01-02T00:00:00.000')
    const model = state.model(), table = model.tables[0], source = sheetTableFilterSource(model.sheets[0], table, model)
    assert.equal(readDataPanelValues(source, table.autoFilter.range, 0, model, sheetTableDataRows(table)).length, 3)
    assert.equal(model.sheets[0].autoFilter, undefined)
  } finally { state.studio.dispose() }
})

test('live relative anchors advance on reapply without authoring history while explicit anchors remain stable after reopen', () => {
  const first = new Date(2026, 0, 31, 12).getTime(), second = new Date(2026, 1, 1, 12).getTime()
  const state = host(['2026-01-31', '2026-02-01'].map(value => sheetTableDateOperandSerial(value))), originalClock = Date.now
  try {
    Date.now = () => first; state.table.setCondition(0, date('today'))
    assert.deepEqual(state.table.getAutoFilter().filteredRows, [2]); assert.equal(state.table.getAutoFilter().columns[0].filterInfo.anchorTime, undefined)
    const history = state.history()
    Date.now = () => second; state.table.reapplyFilter()
    assert.deepEqual(state.model().tables[0].autoFilter.filteredRows, [1]); assert.deepEqual(state.history(), history)
    state.table.setCondition(0, date('today', undefined, first)); assert.deepEqual(state.table.getAutoFilter().filteredRows, [2])
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'fixed-anchor-reopened' }, false)
    assert.equal(reopened.tables[0].autoFilter.columns[0].filterInfo.anchorTime, first)
    assert.equal(reopened.tables[0].autoFilter.columns[0].filterInfo.compareType, 'today')
  } finally { Date.now = originalClock; state.studio.dispose() }
})

test('invalid recursive/public conditions and stale observer parameters leave the original condition and history intact', () => {
  const state = host([1, 2, 3])
  try {
    state.table.setCondition(0, number('above')); const before = cloneModel(state.model()), history = state.history()
    for (const info of [number('topN', -1), date('equal', '2026-02-30'), { conditionType: 'logic', compareType: 'equal', expectedValue: [number('equal', 1), number('equal', 2)] }]) {
      assert.throws(() => state.table.setCondition(0, info)); assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
    }
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.command.set-table-filter') event.params.tableFilter.filterInfo.compareType = 'below' })
    assert.throws(() => state.table.setCondition(0, number('above')), /更改|改变|参数/); listener.dispose()
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
  } finally { state.studio.dispose() }
})
