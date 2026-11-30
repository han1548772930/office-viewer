import { assertWorkbookContent } from './fixtures/assert-model-snapshot.mjs'
import assert from 'node:assert/strict'
import { afterAll, beforeAll, test, vi } from 'vitest'
import { createServer } from 'vite'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { refreshSheetTableFilter } from '../src/features/sheet-tables/sheet-table-filter.ts'
import { resolveSheetCellStyle } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { convertWorkbookTableReferencesToRanges } from '../src/features/sheet-workbench/sheet-table-convert-resources.ts'
import { SHEET_TABLE_CONVERT_COMMAND, SheetTableConvertError, bindSheetTableConvertOptions, prepareSheetTableConvertStyles,
  sheetTableConvertInput, sheetTableConvertOptions } from '../src/features/sheet-tables/sheet-table-convert.ts'

// Deferred drafts: tests, type/build, dev/browser, WASM and Office remain postponed.
const target = { unitId: 'table-convert', sheetId: 'data', tableId: 'orders' }
const range = { startRow: 2, endRow: 5, startCol: 2, endCol: 4 }
function sample() {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = target.unitId; workbook.activeSheetId = sheet.id = target.sheetId; workbook.calculationMode = 'manual'
  sheet.name = "O'Brien Data"; sheet.rowCount = 12; sheet.columnCount = 10
  for (const [offset, values] of [['Input', 'Double', 'Note'], [10, 20, 'first'], [20, 40, 'second'], ['TOTAL', 60, 'summary']].entries()) {
    for (const [column, value] of values.entries()) sheet.cells[`${offset + 2}:${column + 2}`] = createCell(offset + 2, column + 2, value)
  }
  delete sheet.cells['4:4']
  sheet.cells['9:2'] = createCell(9, 2, 'tail')
  sheet.cells['3:3'].formula = '=[@Input]*2'; sheet.cells['3:3'].metadata = { nativeFormula: { type: 'array', formula: '=[@Input]*2' },
    tableCalculatedColumn: { tableId: 'orders', columnId: 'double', formula: '=[@Input]*2' } }
  workbook.tables = [{ id: target.tableId, name: 'Orders', sheetId: sheet.id, range: { ...range },
    columns: [{ id: 'input', name: 'Input' }, { id: 'double', name: 'Double', formula: '=[@Input]*2', formulaIsArray: true }, { id: 'note', name: 'Note' }],
    showHeaderRow: true, showTotalsRow: true, styleName: 'table-default-0', showAutoFilter: true,
    autoFilter: { range: { ...range, endRow: 4 }, columns: { 2: { kind: 'values', selectedItems: [10] } }, filteredRows: [4] } }]
  return workbook
}
function styles(workbook) {
  const sheet = workbook.sheets[0], result = {}
  for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startCol; col <= range.endCol; col++) {
    result[`${row}:${col}`] = resolveSheetCellStyle(sheet, row, col, sheet.cells[`${row}:${col}`], workbook)
  }
  return result
}
async function converted(workbook = sample(), fields = {}, options = {}) {
  const plan = await prepareSheetTableConvertStyles(workbook, { ...target, ...fields }, options)
  convertWorkbookTableReferencesToRanges(plan.workbook, workbook, target.tableId)
  return plan
}

test('convert is an independent strict Office extension with serializable budget DTOs and private task handles', () => {
  assert.equal(SHEET_TABLE_CONVERT_COMMAND, 'sheet.command.convert-table-to-range')
  const controller = new AbortController(), onProgress = () => {}, params = bindSheetTableConvertOptions({ ...target }, { signal: controller.signal, onProgress })
  assert.equal(sheetTableConvertOptions(params).signal, controller.signal); assert.equal(sheetTableConvertOptions(params).onProgress, onProgress)
  assert.deepEqual(JSON.parse(JSON.stringify(params)), target)
  for (const fields of [{ signal: controller.signal }, { onProgress }, { range }, { timeoutMs: 0 }, { timeoutMs: Infinity },
    { maxMaterializationBytes: -1 }, { maxMaterializationBytes: 2 ** 32 }, { subUnitId: 'other' }]) {
    assert.throws(() => sheetTableConvertInput({ ...target, ...fields }))
  }
})

test('conversion materializes every sparse cell with physical table header/stripes/last-row appearance and preserves all values', async () => {
  const workbook = sample(), before = cloneModel(workbook), expected = styles(workbook), plan = await converted(workbook)
  assert.deepEqual(plan.workbook.tables, []); assert.equal(plan.metrics.cellCount, 12); assert.equal(plan.metrics.createdCells, 1)
  assert.equal(plan.workbook.sheets[0].cells['4:4'].value, null); assert.equal(plan.workbook.sheets[0].cells['4:4'].formula, null)
  for (const [key, cell] of Object.entries(workbook.sheets[0].cells)) assert.equal(plan.workbook.sheets[0].cells[key].value, cell.value)
  for (const [key, style] of Object.entries(styles(plan.workbook))) {
    // Empty borders/metadata explicitly lock the absence of inherited decorations.
    assert.deepEqual(style, { ...expected[key], border: expected[key].border ?? {}, metadata: expected[key].metadata ?? {} })
  }
  assert.deepEqual(workbook, before); assert.equal(plan.workbook.sheets[0].cells['9:2'].value, 'tail')
})

test('headerless, stripe-disabled and physical-last-row variants preserve the exact modeled palette after the table is gone', async () => {
  for (const flags of [{ showHeaderRow: false }, { showRowStripes: false }, { showColumnStripes: true }, { showTotalsRow: false }]) {
    const workbook = sample(); Object.assign(workbook.tables[0], flags)
    const expected = styles(workbook), { workbook: next } = await converted(workbook)
    for (const [key, value] of Object.entries(styles(next))) assert.deepEqual(value,
      { ...expected[key], border: expected[key].border ?? {}, metadata: expected[key].metadata ?? {} })
  }
})

test('default/row/column/range sources and full direct style resets are frozen without erasing original style references or extensions', async () => {
  const workbook = sample(), sheet = workbook.sheets[0]
  workbook.defaultStyle = { font: { family: 'Arial', size: 12 }, fill: '#eeeeee' }
  workbook.styles = { Named: { font: { bold: true }, border: { top: { style: 'double', color: '#123456' } }, metadata: { sourceStyle: { extension: { author: 'kept' } } } } }
  sheet.columnStyles = { 3: { numberFormat: '0.000' } }; sheet.rowStyles = { 3: { font: { italic: true } } }
  workbook.rangeThemes = { Ordinary: { name: 'Ordinary', wholeStyle: { fill: '#abcdef' } } }
  sheet.rangeThemeRules = [{ id: 'range-theme', themeName: 'Ordinary', range: { ...range } }]
  const cell = sheet.cells['3:3']; cell.authoredStyleReference = 'Named'; cell.clearedStyleProperties = ['font.bold']; cell.themeStyle = { font: { underline: true } }
  cell.authoredStyle = { fill: null, border: {}, metadata: { sourceStyle: { unknownNativeField: 'retained' } } }
  const expected = styles(workbook), next = (await converted(workbook)).workbook, actual = next.sheets[0].cells['3:3']
  assert.equal(actual.authoredStyleReference, 'Named'); assert.deepEqual(actual.clearedStyleProperties, ['font.bold']); assert.deepEqual(actual.themeStyle, cell.themeStyle)
  assert.deepEqual(next.styles, workbook.styles); assert.deepEqual(next.sheets[0].rangeThemeRules, sheet.rangeThemeRules)
  assert.equal(actual.authoredStyle.metadata.sourceStyle.unknownNativeField, 'retained')
  assert.deepEqual(styles(next)['3:3'], { ...expected['3:3'], border: {}, metadata: expected['3:3'].metadata })
})

test('structured formulas become absolute A1, strings stay literal, array markers synchronize and automatic-column bindings are removed', async () => {
  const workbook = sample(); workbook.sheets[0].cells['0:0'] = { ...createCell(0, 0, 30), formula: '=SUM(Orders[Input])+"Orders[Input]"' }
  const next = (await converted(workbook)).workbook, cell = next.sheets[0].cells['3:3']
  assert.equal(cell.formula, "='O''Brien Data'!$C$4*2"); assert.equal(cell.metadata.nativeFormula.formula, cell.formula)
  assert.equal(cell.metadata.tableCalculatedColumn, undefined)
  assert.equal(next.sheets[0].cells['0:0'].formula, '=SUM(\'O\'\'Brien Data\'!$C$4:$C$5)+"Orders[Input]"')
})

test('conditional formats and validations remain live rules while their table references change independently of frozen base styles', async () => {
  const workbook = sample(), sheet = workbook.sheets[0]
  sheet.conditionalFormats = [{ id: 'cf', type: 'expression', formula1: '=[@Input]>15', ranges: [{ ...range, startRow: 3, endRow: 4 }],
    priority: 1, stopIfTrue: false, style: { fill: '#ff0000' } }]
  sheet.dataValidations = [{ id: 'dv', type: 'custom', formula1: '=SUM(Orders[Input])>0', ranges: [{ ...range, startRow: 3, endRow: 4 }], allowBlank: true }]
  const next = (await converted(workbook)).workbook.sheets[0]
  assert.equal(next.conditionalFormats[0].style.fill, '#ff0000'); assert.ok(next.conditionalFormats[0].formula1.includes('INDEX('))
  assert.equal(next.dataValidations[0].formula1, "=SUM('O''Brien Data'!$C$4:$C$5)>0")
  assert.notEqual(next.cells['3:2'].authoredStyle.fill, '#ff0000')
})

test('native, unresolved named or unprojected XML/pattern/gradient styles reject atomically instead of flattening default Canvas colors', async () => {
  for (const source of [{ styleName: 'Unknown' }, { nativeStyleSource: { styleXml: '<tableStyle/>', differentialFormatsXml: [] } },
    { nativeStyleSource: { styleXml: '<tableStyle/>', differentialFormatsXml: [] }, styleDefinition: { name: 'Mapped', wholeStyle: { fill: '#123456' } } },
    { styleDefinition: { name: 'Custom', wholeStyle: { metadata: { gradientFill: { stops: [] } } } } }]) {
    const workbook = sample(); Object.assign(workbook.tables[0], source); const before = cloneModel(workbook)
    await assert.rejects(prepareSheetTableConvertStyles(workbook, target), error => error instanceof SheetTableConvertError && error.code === 'TABLE_CONVERT_STYLE_UNSUPPORTED')
    assert.deepEqual(workbook, before)
  }
})

test('preflight memory limits, abort and stale owners reject without publishing even a partial format candidate', async () => {
  const workbook = sample(), before = cloneModel(workbook)
  await assert.rejects(prepareSheetTableConvertStyles(workbook, { ...target, maxMaterializationBytes: 1 }), error => error.code === 'TABLE_CONVERT_MEMORY_LIMIT')
  const task = new AbortController(); task.abort()
  await assert.rejects(prepareSheetTableConvertStyles(workbook, target, { signal: task.signal }), error => error.code === 'TABLE_CONVERT_CANCELLED')
  await assert.rejects(prepareSheetTableConvertStyles(workbook, target, { assertCurrent() { throw new Error('stale owner') } }), /stale owner/)
  assert.deepEqual(workbook, before)
})

test('materialization yields a macro task, handles external cancellation, and reports one stable task/document/revision identity', async () => {
  const workbook = sample(), before = cloneModel(workbook), task = new AbortController(), seen = []
  workbook.tables[0].range.endRow = 1000; const enlarged = cloneModel(workbook)
  let cancel
  try {
    await assert.rejects(prepareSheetTableConvertStyles(workbook, { ...target, expectedRevision: 7 }, { signal: task.signal,
      onProgress(value) { seen.push(value); if (value.processed === 0) cancel = setTimeout(() => task.abort(), 0) } }), error => error.code === 'TABLE_CONVERT_CANCELLED')
    assert.ok(seen.some(value => value.processed > 0)); assert.equal(new Set(seen.map(value => value.requestId)).size, 1)
    assert.ok(seen.every(value => value.documentId === target.unitId && value.baseRevision === 7 && value.kind === 'tableConvert'))
    assert.deepEqual(workbook, enlarged); assert.deepEqual(before.tables[0].range, range)
  } finally { clearTimeout(cancel) }
})

test('a task deadline rejects detached formatting without touching source values or styles', async () => {
  const workbook = sample(), before = cloneModel(workbook)
  vi.useFakeTimers({ toFake: ['performance'] })
  try {
    await assert.rejects(prepareSheetTableConvertStyles(workbook, { ...target, timeoutMs: 5 }, {
      onProgress() { vi.advanceTimersByTime(6) },
    }), error => error.code === 'TABLE_CONVERT_TIMEOUT')
    assert.deepEqual(workbook, before)
  } finally { vi.useRealTimers() }
})

let server, api
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
function host(workbook = sample()) {
  const studio = new api.OfficeStudio({ workbook }), book = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet()
  return { studio, book, sheet, table: sheet.getTableById('orders'), model: () => studio.getWorkbookModel(workbook.id),
    depth: () => { const state = studio.editor.history.units[workbook.id]; return { undo: state.undo.length, redo: state.redo.length } } }
}

test('Facade conversion uses one asynchronous history record and survives internal save/reopen with absolute formulas and styles', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth(); assert.equal(await state.sheet.convertTableToRange('missing'), false)
    assert.equal(await state.table.convertToRange(), true)
    const after = cloneModel(state.model()); assert.equal(state.depth().undo, depth.undo + 1); assert.deepEqual(after.tables, [])
    assert.equal(after.sheets[0].cells['3:3'].formula, "='O''Brien Data'!$C$4*2")
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'converted-reopened' }, false)
    assert.deepEqual(reopened.tables, []); assert.deepEqual(reopened.sheets[0].cells, after.sheets[0].cells)
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assertWorkbookContent(state.model(), after)
  } finally { state.studio.dispose() }
})

test('sync dispatch rejects before command work and serializable observers contain no task handles', async () => {
  const state = host(), observed = [], listener = state.studio.events.addEvent('CommandExecuted', event => { if (event.id === SHEET_TABLE_CONVERT_COMMAND) observed.push(event) })
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    assert.throws(() => state.studio.executeCommandSync(SHEET_TABLE_CONVERT_COMMAND, target), /异步/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
    await state.table.convertToRange({ signal: new AbortController().signal, onProgress() {} })
    assert.equal(observed.length, 1); assert.equal(Object.hasOwn(observed[0].params, 'signal'), false); assert.equal(Object.hasOwn(observed[0].params, 'onProgress'), false)
  } finally { listener.dispose(); state.studio.dispose() }
})

test('formula-dependent protection on another worksheet rejects conversion before losing the table or modifying format/history', async () => {
  const model = sample(), report = createBlankSheet('Report'); report.id = 'report'; model.sheets.push(report)
  report.cells['0:0'] = { ...createCell(0, 0, 30), formula: '=SUM(Orders[Input])' }
  report.rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView',
    ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
  const state = host(model)
  try {
    const before = cloneModel(state.model()), depth = state.depth(); await assert.rejects(state.table.convertToRange(), /保护|权限/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('cancel and revision changes during preparation publish no stale candidate', async () => {
  for (const action of ['cancel', 'revision']) {
    const model = sample(); model.tables[0].range.endRow = 400; model.sheets[0].rowCount = 500
    refreshSheetTableFilter(model.sheets[0], model.tables[0], model)
    const state = host(model), task = new AbortController()
    try {
      const depth = state.depth(), before = cloneModel(state.model()); let changed = false
      await assert.rejects(state.table.convertToRange({ signal: task.signal, onProgress() {
        if (changed) return; changed = true
        if (action === 'cancel') task.abort()
        else state.sheet.getRange('A1').setValue('new revision')
      } }), /取消|改变|更改/)
      assert.deepEqual(state.model().tables, before.tables); assert.equal(state.depth().undo, depth.undo + Number(action === 'revision'))
      for (const key of Object.keys(before.sheets[0].cells)) assert.deepEqual(state.model().sheets[0].cells[key], before.sheets[0].cells[key])
    } finally { state.studio.dispose() }
  }
})

test('replacing the private task context during progress rejects the prepared candidate', async () => {
  const state = host()
  let params
  params = api.bindSheetTableConvertOptions({ ...target }, { onProgress() { api.bindSheetTableConvertOptions(params, {}) } })
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    await assert.rejects(state.studio.executeCommand(SHEET_TABLE_CONVERT_COMMAND, params), /参数|任务|改变/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('queued cancellation can run before the shared reference pass and again before final commit', async () => {
  const state = host(), controller = new AbortController()
  let first, second
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    await assert.rejects(state.table.convertToRange({ signal: controller.signal, onProgress(value) {
      if (value.phase === 'references') first = setTimeout(() => { second = setTimeout(() => controller.abort(), 0) }, 0)
    } }), /取消/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { clearTimeout(first); clearTimeout(second); state.studio.dispose() }
})

test('BeforeCommand argument mutation and stale explicit history/user targets reject before asynchronous work', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    for (const context of [{ expectedRevision: state.studio.getWorkbookRevision(target.unitId) + 1 },
      { expectedHistoryGeneration: state.studio.editor.history.captureSavepoint(target.unitId).generation + 1 }, { expectedUserId: 'another' }]) {
      await assert.rejects(state.table.convertToRange({}, context)); assert.deepEqual(state.model(), before)
    }
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === SHEET_TABLE_CONVERT_COMMAND) event.params.maxMaterializationBytes = 1 })
    try { await assert.rejects(state.table.convertToRange(), /参数|改变|更改/) } finally { listener.dispose() }
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('BeforeCommand cannot rebind the original private cancellation/progress/owner context', async () => {
  const state = host(), controller = new AbortController(), params = api.bindSheetTableConvertOptions({ ...target }, { signal: controller.signal })
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === SHEET_TABLE_CONVERT_COMMAND) api.bindSheetTableConvertOptions(event.params, { signal: new AbortController().signal })
  })
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    await assert.rejects(state.studio.executeCommand(SHEET_TABLE_CONVERT_COMMAND, params), /任务|改变|更改/)
    assert.deepEqual(params, target); assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { listener.dispose(); state.studio.dispose() }
})

test('unsupported structured union conversion keeps original metadata, style sources and history intact', async () => {
  const model = sample(); model.sheets[0].cells['0:0'] = { ...createCell(0, 0, null), formula: '=SUM(Orders[[#Headers],[#Totals],[Input]])' }
  const state = host(model)
  try {
    const before = cloneModel(state.model()), depth = state.depth(); await assert.rejects(state.table.convertToRange(), /TABLE_CONVERT_UNION_REQUIRED/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('post-commit observers see ordinary A1 references and their replacement selection is preserved', async () => {
  const state = host(), events = []
  const listener = state.studio.events.addEvent('SheetValueChanged', event => {
    if (event.sheetId === target.sheetId && !state.model().tables.length) {
      events.push(state.model().sheets[0].cells['3:3'].formula)
      state.sheet.getRange('A1').activate()
    }
  })
  try {
    await state.table.convertToRange(); assert.ok(events.every(value => value === "='O''Brien Data'!$C$4*2"))
    assert.equal(state.studio.getSelectionState(target.unitId, target.sheetId).primary.row, 0)
    assert.equal(state.studio.getSelectionState(target.unitId, target.sheetId).primary.column, 0)
  } finally { listener.dispose(); state.studio.dispose() }
})
