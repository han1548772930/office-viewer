import { assertWorkbookContent } from './fixtures/assert-model-snapshot.js'
import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { RangeThemeStyle } from '../src/features/sheet-workbench/sheet-range-theme-style.ts'
import { SHEET_BUILTIN_RANGE_THEME_NAMES } from '../src/features/sheet-workbench/sheet-range-theme-presets.ts'
import { resolveSheetCellStyle } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { SHEET_TABLE_BUILTIN_THEME_NAMES, resolveSheetTableStyle } from '../src/features/sheet-tables/sheet-table-style.ts'
import { SHEET_TABLE_THEME_COMMANDS, SHEET_TABLE_CUSTOM_THEME_LIMIT, createSheetTableCustomTheme, prepareSheetTableThemeChange,
  setSheetTableThemeColor, sheetTableThemeTextColor, sheetTableThemeInput } from '../src/features/sheet-tables/sheet-table-theme.ts'

// Deferred drafts: implementation phase does not execute tests/dev/type/build/Office checks.
const target = { unitId: 'table-theme', sheetId: 'data', tableId: 'orders' }
const range = { startRow: 2, endRow: 5, startCol: 2, endCol: 3 }
function sample(shared = false) {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = target.unitId; workbook.activeSheetId = sheet.id = target.sheetId; workbook.calculationMode = 'manual'
  sheet.name = 'Data'; sheet.rowCount = 12; sheet.columnCount = 10
  for (const [offset, values] of [['Region', 'Sales'], ['North', 10], ['South', 20], ['TOTAL', 30]].entries()) {
    for (const [column, value] of values.entries()) sheet.cells[`${offset + 2}:${column + 2}`] = createCell(offset + 2, column + 2, value)
  }
  workbook.tables = [{ id: target.tableId, name: 'Orders', sheetId: sheet.id, range: { ...range },
    columns: [{ id: 'region', name: 'Region' }, { id: 'sales', name: 'Sales' }], showHeaderRow: true, showTotalsRow: true,
    styleName: 'table-default-0', showAutoFilter: true, autoFilter: { range: { ...range, endRow: 4 }, columns: {}, filteredRows: [] } }]
  if (shared) {
    workbook.rangeThemes = { 'table-custom-1': { name: 'table-custom-1', headerRowStyle: { fill: '#112233' }, firstRowStyle: { fill: '#445566' } },
      'table-custom-2': { name: 'table-custom-2', headerRowStyle: { fill: '#abcdef' } } }
    workbook.tables[0].styleName = 'table-custom-1'
    const report = createBlankSheet('Report'); report.id = 'report'; report.rowCount = 12; report.columnCount = 10; workbook.sheets.push(report)
    workbook.tables.push({ ...cloneModel(workbook.tables[0]), id: 'peer', name: 'Peer', sheetId: report.id })
    report.rangeThemeRules = [{ id: 'shared', themeName: 'table-custom-1', range: { startRow: 7, endRow: 9, startCol: 1, endCol: 4 } },
      { id: 'kept', themeName: 'table-custom-2', range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } }]
  }
  return workbook
}
function prepare(kind, fields, workbook = sample()) { return prepareSheetTableThemeChange(workbook, sheetTableThemeInput({ ...target, ...fields }, kind), kind) }
const themeJSON = { name: 'table-custom-1', headerRowStyle: { bg: { rgb: '#123456' }, cl: { rgb: '#ffffff' }, bd: { t: { s: 1, cl: { rgb: '#202020' } } } },
  firstRowStyle: { bg: { rgb: '#eeeeee' } }, customExtension: { source: 'author' } }

test('fixed add/remove IDs admit one detached JSON or builder definition and normalize public style aliases', () => {
  assert.deepEqual(SHEET_TABLE_THEME_COMMANDS, { add: 'sheet.command.add-table-theme', remove: 'sheet.command.remove-table-theme' })
  const builder = new RangeThemeStyle(themeJSON.name, themeJSON)
  const json = sheetTableThemeInput({ ...target, themeStyleJson: themeJSON }, 'add'), built = sheetTableThemeInput({ ...target, themeStyle: builder }, 'add')
  assert.deepEqual(built.definition, json.definition); assert.equal(json.definition.headerRowStyle.fill, '#123456')
  assert.equal(json.definition.headerRowStyle.border.top.style, 'thin'); assert.deepEqual(json.definition.metadata.customExtension, { source: 'author' })
  builder.headerRowStyle = { bg: { rgb: '#ffffff' } }; assert.equal(built.definition.headerRowStyle.fill, '#123456')
})

test('invalid DTOs, shadowing builtins, invalid Unicode and mismatched hosts are rejected before preparation', () => {
  for (const fields of [{}, { themeStyleJson: themeJSON, themeStyle: new RangeThemeStyle('Other') }, { themeStyle: {} },
    { themeStyleJson: themeJSON, extra: true }, { themeStyleJson: { name: 'bad\u0000' } }, { themeStyleJson: { name: '\ud800' } },
    { themeStyleJson: { name: 'x'.repeat(256) } }, { subUnitId: 'other', themeStyleJson: themeJSON }]) {
    assert.throws(() => sheetTableThemeInput({ ...target, ...fields }, 'add'))
  }
  for (const name of [...SHEET_TABLE_BUILTIN_THEME_NAMES, ...SHEET_BUILTIN_RANGE_THEME_NAMES]) {
    assert.throws(() => sheetTableThemeInput({ ...target, themeStyleJson: { name } }, 'add'))
    assert.throws(() => sheetTableThemeInput({ ...target, themeName: name }, 'remove'))
  }
  assert.throws(() => sheetTableThemeInput({ ...target, themeName: 'Custom', themeStyleJson: themeJSON }, 'remove'))
})

test('new table themes include all four physical boundary borders and use collision-free monotonically numbered names', () => {
  const workbook = sample(); workbook.rangeThemes = { 'table-custom-8': { name: 'table-custom-8' }, 'table-custom-other': { name: 'table-custom-other' }, 'table-custom-2': { name: 'table-custom-2' } }
  const created = createSheetTableCustomTheme(workbook)
  assert.equal(created.name, 'table-custom-9')
  for (const [section, edge] of [['headerRowStyle', 'top'], ['headerColumnStyle', 'left'], ['lastColumnStyle', 'right'], ['lastRowStyle', 'bottom']]) {
    assert.deepEqual(created[section].border[edge], { style: 'thin', color: 'rgb(95,101,116)' })
  }
  workbook.rangeThemes = Object.fromEntries(Array.from({ length: SHEET_TABLE_CUSTOM_THEME_LIMIT }, (_, index) => [`table-custom-${index + 1}`, { name: `table-custom-${index + 1}` }]))
  assert.throws(() => createSheetTableCustomTheme(workbook), /11/)
  delete workbook.rangeThemes['table-custom-6']; assert.equal(createSheetTableCustomTheme(workbook).name, 'table-custom-12')
})

test('choosing a color keeps fonts/borders/extensions and releases old theme/tint color dependencies', () => {
  const original = { name: 'Custom', headerRowStyle: { font: { bold: true, size: 15 }, border: { top: { style: 'double', color: '#112233' } },
    metadata: { sourceStyle: { bg: { th: 1, tint: 0.5 }, cl: { th: 0 }, extension: 'kept' } } }, metadata: { author: 'kept' } }
  const before = cloneModel(original), dark = setSheetTableThemeColor(original, 'headerRowStyle', '#123456')
  assert.equal(dark.headerRowStyle.font.color, '#ffffff'); assert.equal(dark.headerRowStyle.font.bold, true)
  assert.deepEqual(dark.headerRowStyle.border, original.headerRowStyle.border); assert.deepEqual(dark.headerRowStyle.metadata.sourceStyle, { extension: 'kept' })
  assert.equal(setSheetTableThemeColor(dark, 'firstRowStyle', '#fff').firstRowStyle.font.color, '#000000')
  assert.equal(setSheetTableThemeColor(dark, 'firstRowStyle', '#0000').firstRowStyle.font.color, '#000000')
  assert.deepEqual(original, before); assert.throws(() => setSheetTableThemeColor(original, 'wholeStyle', '#ffffff'))
  assert.throws(() => setSheetTableThemeColor(original, 'headerRowStyle', 'invalid'))
})

test('catalog registration and selection prepare together while cell values/formulas/filters remain intact', () => {
  const workbook = sample(), before = cloneModel(workbook), plan = prepare('add', { themeStyleJson: themeJSON }, workbook)
  assert.equal(plan.workbook.tables[0].styleName, themeJSON.name); assert.equal(plan.workbook.rangeThemes[themeJSON.name].headerRowStyle.fill, '#123456')
  assert.deepEqual(plan.workbook.sheets[0].cells, workbook.sheets[0].cells); assert.deepEqual(plan.workbook.tables[0].autoFilter, workbook.tables[0].autoFilter)
  assert.deepEqual(plan.affected.data, [range]); assert.deepEqual(workbook, before)
})

test('replacing an existing theme preserves catalog ordering, updates every live shared dependency and owns detached definitions', () => {
  const workbook = sample(true), plan = prepare('add', { themeStyleJson: themeJSON }, workbook)
  assert.deepEqual(Object.keys(plan.workbook.rangeThemes), Object.keys(workbook.rangeThemes))
  assert.equal(resolveSheetTableStyle(plan.workbook.sheets[1], 2, 2, plan.workbook).fill, '#123456')
  assert.ok(plan.affected.report.some(item => item.startRow <= 2 && item.endRow >= 5))
  assert.ok(plan.affected.report.some(item => item.startRow <= 7 && item.endRow >= 9))
  plan.workbook.rangeThemes['table-custom-2'].headerRowStyle.fill = '#000000'; assert.equal(workbook.rangeThemes['table-custom-2'].headerRowStyle.fill, '#abcdef')
})

test('explicit add replaces target inline/native style while other independently owned same-name Office styles remain independent', () => {
  const workbook = sample(true), targetTable = workbook.tables[0], peer = workbook.tables[1]
  for (const table of [targetTable, peer]) {
    table.styleDefinition = { name: themeJSON.name, headerRowStyle: { fill: '#fedcba' } }
    table.nativeStyleSource = { styleXml: '<tableStyle/>', differentialFormatsXml: [] }
  }
  const plan = prepare('add', { themeStyleJson: themeJSON }, workbook)
  assert.equal(plan.workbook.tables[0].styleDefinition, undefined); assert.equal(plan.workbook.tables[0].nativeStyleSource, undefined)
  assert.deepEqual(plan.workbook.tables[1].nativeStyleSource, peer.nativeStyleSource)
  assert.equal(resolveSheetTableStyle(plan.workbook.sheets[1], 2, 2, plan.workbook).fill, '#fedcba')
})

test('deleting shared custom themes selects a remaining custom fallback and removes only the corresponding ordinary range rules', () => {
  const workbook = sample(true), plan = prepare('remove', { themeName: 'table-custom-1' }, workbook)
  assert.equal(plan.themeName, 'table-custom-2'); assert.equal(Object.hasOwn(plan.workbook.rangeThemes, 'table-custom-1'), false)
  assert.deepEqual(plan.workbook.tables.map(table => table.styleName), ['table-custom-2', 'table-custom-2'])
  assert.deepEqual(plan.workbook.sheets[1].rangeThemeRules.map(rule => rule.id), ['kept'])
  assert.deepEqual(plan.workbook.sheets[0].cells, workbook.sheets[0].cells)
})

test('last-theme deletion falls back to the first fixed default, including the fixed target-table behavior when removing an unselected custom', () => {
  const workbook = sample(true); delete workbook.rangeThemes['table-custom-2']
  workbook.tables[0].styleName = 'table-default-5'
  const plan = prepare('remove', { themeName: 'table-custom-1' }, workbook)
  assert.deepEqual(plan.workbook.tables.map(table => table.styleName), ['table-default-0', 'table-default-0'])
  assert.throws(() => prepare('remove', { themeName: 'not-registered' }, workbook))
})

test('direct cell formatting stays authoritative after applying and editing a custom table theme', () => {
  const workbook = sample(); workbook.sheets[0].cells['2:2'].authoredStyle = { fill: '#fedcba', font: { italic: true } }
  const next = prepare('add', { themeStyleJson: themeJSON }, workbook).workbook, sheet = next.sheets[0]
  const style = resolveSheetCellStyle(sheet, 2, 2, sheet.cells['2:2'], next)
  assert.equal(style.fill, '#fedcba'); assert.equal(style.font.italic, true)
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

test('public Worksheet addTableTheme and table builder API register/select once, save/reopen, undo and redo', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    assert.equal(await state.sheet.addTableTheme('missing', themeJSON), false)
    assert.equal(await state.sheet.addTableTheme('orders', themeJSON), true)
    const after = cloneModel(state.model()); assert.equal(state.depth().undo, depth.undo + 1)
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'theme-reopened' }, false)
    assert.deepEqual(reopened.rangeThemes, after.rangeThemes); assert.equal(reopened.tables[0].styleName, themeJSON.name)
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assertWorkbookContent(state.model(), after)
    state.table.addTheme(new api.RangeThemeStyle('table-custom-2', { firstRowStyle: { bg: { rgb: '#000000' } } }))
    assert.equal(state.model().tables[0].styleName, 'table-custom-2'); assert.equal(state.depth().undo, depth.undo + 2)
  } finally { state.studio.dispose() }
})

test('overwriting a shared definition has one history entry and undo restores its old value, table choice and complete rule set', () => {
  const state = host(sample(true))
  try {
    const before = cloneModel(state.model()), depth = state.depth(); state.table.addTheme(themeJSON)
    const after = cloneModel(state.model()); assert.equal(state.depth().undo, depth.undo + 1)
    assert.equal(resolveSheetTableStyle(after.sheets[1], 2, 2, after).fill, '#123456')
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assertWorkbookContent(state.model(), after)
  } finally { state.studio.dispose() }
})

test('custom deletion restores all dependent tables, definition and removed rules through one undo', async () => {
  const state = host(sample(true))
  try {
    const before = cloneModel(state.model()), depth = state.depth(); assert.equal(await state.sheet.removeTableTheme('orders', 'table-custom-1'), true)
    const after = cloneModel(state.model()); assert.equal(state.depth().undo, depth.undo + 1)
    assert.equal(after.tables[1].styleName, 'table-custom-2'); assert.deepEqual(after.sheets[1].rangeThemeRules.map(rule => rule.id), ['kept'])
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assertWorkbookContent(state.model(), after)
  } finally { state.studio.dispose() }
})

test('protected dependent tables or ordinary range rules reject theme edits and deletion without history or partial catalog changes', () => {
  for (const kind of ['add', 'remove']) for (const locked of [range, { startRow: 7, endRow: 9, startCol: 1, endCol: 4 }]) {
    const model = sample(true); model.sheets[1].rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'owner', allowedUserIds: [],
      editState: 'onlyMe', viewState: 'othersCanView', ranges: [locked] }]
    const state = host(model)
    try {
      const before = cloneModel(state.model()), depth = state.depth()
      assert.throws(() => kind === 'add' ? state.table.addTheme(themeJSON) : state.table.removeTheme('table-custom-1'), /保护|权限/)
      assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
    } finally { state.studio.dispose() }
  }
})

test('stale revision/history/user and BeforeCommand argument mutation reject before publishing a custom theme', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    for (const context of [{ expectedRevision: state.studio.getWorkbookRevision(target.unitId) + 1 },
      { expectedHistoryGeneration: state.studio.editor.history.captureSavepoint(target.unitId).generation + 1 }, { expectedUserId: 'another' }]) {
      assert.throws(() => state.table.addTheme(themeJSON, context)); assert.deepEqual(state.model(), before)
    }
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === SHEET_TABLE_THEME_COMMANDS.add) event.params.themeStyleJson.firstRowStyle.bg.rgb = '#ff0000' })
    try { assert.throws(() => state.table.addTheme(cloneModel(themeJSON)), /参数|改变|更改/) } finally { listener.dispose() }
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('theme notifications expose the committed definition to all affected sheet observers without physical structure events', () => {
  const state = host(sample(true)), values = [], structure = []
  const changed = state.studio.events.addEvent('SheetValueChanged', event => values.push({ event, fill: state.model().rangeThemes[themeJSON.name]?.headerRowStyle.fill }))
  const shifted = state.studio.events.addEvent('SheetStructureChanged', event => structure.push(event))
  try {
    state.table.addTheme(themeJSON)
    assert.ok(values.some(({ event }) => event.sheetId === 'data')); assert.ok(values.some(({ event }) => event.sheetId === 'report'))
    assert.ok(values.every(value => value.fill === '#123456')); assert.deepEqual(structure, [])
  } finally { changed.dispose(); shifted.dispose(); state.studio.dispose() }
})

test('fixed RangeThemeStyle input retains its prototype and an observer cannot mutate its owned definition before execution', () => {
  const state = host(), builder = new api.RangeThemeStyle('table-custom-1', { headerRowStyle: { bg: { rgb: '#123456' } } })
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === SHEET_TABLE_THEME_COMMANDS.add) {
      assert.ok(event.params.themeStyle instanceof api.RangeThemeStyle)
      event.params.themeStyle.headerRowStyle = { bg: { rgb: '#ff0000' } }
    }
  })
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    assert.throws(() => state.table.addTheme(builder), /参数|改变|更改/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { listener.dispose(); state.studio.dispose() }
})

test('pure theme changes do not revalidate unrelated existing invalid values', () => {
  const model = sample(); model.sheets[0].dataValidations = [{ id: 'invalid-existing', type: 'custom', formula1: '=FALSE()', allowBlank: false,
    showErrorMessage: true, errorStyle: 'stop', ranges: [{ startRow: 3, endRow: 4, startCol: 3, endCol: 3 }] }]
  const state = host(model)
  try { assert.doesNotThrow(() => state.table.addTheme(themeJSON)); assert.equal(state.model().sheets[0].cells['3:3'].value, 10) }
  finally { state.studio.dispose() }
})


test('custom table preview and stored font use the same fixed RGB brightness threshold', () => {
  for (const [fill, text] of [['#7f7f7f', '#ffffff'], ['#808080', '#000000'], ['#f00', '#ffffff'], ['#0f0', '#000000'], ['#0000', '#000000']]) {
    assert.equal(sheetTableThemeTextColor(fill), text)
    assert.equal(setSheetTableThemeColor({ name: 'table-custom-1' }, 'lastRowStyle', fill).lastRowStyle.font.color, text)
  }
  assert.equal(sheetTableThemeTextColor('rgb(255, 0, 0)'), '#ffffff')
  assert.equal(sheetTableThemeTextColor('rgba(0,0,0,0.2)'), '#000000')
})
