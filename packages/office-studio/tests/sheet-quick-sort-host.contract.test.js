import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { effectScope, ref, shallowReactive } from 'vue'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { useSheetSortFilterWorkbench } from '../src/components/spreadsheet/use-sheet-sort-filter.ts'

// Implementation-phase drafts. Test, type, build and browser execution remain deferred.
let vite, OfficeStudio, FOffice
beforeAll(async () => {
  vite = await createServer({ configFile: './vite.config.ts', server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio, FOffice } = await vite.ssrLoadModule('/packages/office-studio/src/index.ts'))
}, 60_000)
afterAll(async () => { await vite?.close() })
const range = (startRow = 0, startCol = 1, endRow = 2, endCol = startCol) => ({ startRow, startCol, endRow, endCol })
function host(source = range(), configure = () => {}) {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = 'quick-sort-host'; model.activeSheetId = sheet.id = 'data'; model.calculationMode = 'manual'
  sheet.rowCount = 40; sheet.columnCount = 10
  for (const [row, values] of [['row-c', 'c'], ['row-a', 'a'], ['row-b', 'b']].entries()) {
    values.forEach((value, col) => { sheet.cells[`${row}:${col}`] = createCell(row, col, value) })
  }
  configure(model, sheet)
  const studio = new OfficeStudio({ workbook: model, currentUserId: 'local-user' }), book = FOffice.newAPI(studio).getActiveWorkbook()
  const primary = { row: source.startRow, column: source.startCol }
  studio.setSelections(model.id, sheet.id, [{ startRow: source.startRow, endRow: source.endRow, startColumn: source.startCol, endColumn: source.endCol }], { primary })
  const state = shallowReactive({ studio, unitId: model.id, sheetId: sheet.id, userId: 'local-user', active: true, blocked: false, ranges: [source], primary })
  const scope = effectScope(), busy = ref(false), progress = ref(''), refreshed = [], notifications = []
  const controller = scope.run(() => useSheetSortFilterWorkbench({ state: () => state, open: ref(false), mode: ref('sort'),
    sourceRange: ref(''), sourcePrimary: ref(), tableId: ref(), busy, progress,
    refresh: (_studio, unitId, current) => { if (current()) refreshed.push(unitId) }, focus: () => {}, notify: (_type, message) => notifications.push(message) }))
  const values = () => book.getActiveSheet().getRange('A1:B3').getValues()
  const history = () => studio.editor.history.units[model.id]?.undo.length ?? 0
  return { studio, book, state, scope, controller, busy, progress, refreshed, notifications, values, history,
    dispose: () => { scope.stop(); studio.dispose() } }
}

test('a single-cell quick sort expands the row records and uses one undo, redo and reopened content record', async () => {
  const h = host(range(1, 1, 1))
  try {
    const before = h.values(), depth = h.history()
    assert.equal(h.controller.canSort.value, true)
    await h.controller.sortSelection(true)
    assert.equal(h.controller.quickSortRequest.value, undefined)
    assert.deepEqual(h.values(), [['row-a', 'a'], ['row-b', 'b'], ['row-c', 'c']]); assert.equal(h.history(), depth + 1)
    h.book.undo(); assert.deepEqual(h.values(), before)
    h.book.redo(); assert.deepEqual(h.values(), [['row-a', 'a'], ['row-b', 'b'], ['row-c', 'c']])
    const reopened = new OfficeStudio({ workbook: JSON.parse(JSON.stringify(h.book.save())) })
    try { assert.deepEqual(FOffice.newAPI(reopened).getActiveWorkbook().getActiveSheet().getRange('A1:B3').getValues(), h.values()) }
    finally { reopened.dispose() }
  } finally { h.dispose() }
})

for (const choice of ['keep', 'extend']) test(`partial-column quick-sort ${choice} preserves the chosen records and one content history`, async () => {
  const h = host()
  try {
    const depth = h.history(), pending = h.controller.sortSelection(true)
    assert.equal(h.controller.quickSortRequest.value.canExtend, true); assert.equal(h.history(), depth)
    h.controller.chooseQuickSortRange(choice); await pending
    assert.deepEqual(h.values().map(row => row[0]), choice === 'keep' ? ['row-c', 'row-a', 'row-b'] : ['row-a', 'row-b', 'row-c'])
    assert.deepEqual(h.values().map(row => row[1]), ['a', 'b', 'c']); assert.equal(h.history(), depth + 1)
  } finally { h.dispose() }
})

test('cancelling the ordinary sort decision preserves content, selection, redo and pending history', async () => {
  const h = host()
  try {
    const before = h.values(), selection = structuredClone(h.studio.getSelectionState(h.state.unitId, h.state.sheetId)), depth = h.history()
    const pending = h.controller.sortSelection(false)
    h.controller.chooseQuickSortRange('cancel'); await pending
    assert.deepEqual(h.values(), before); assert.equal(h.history(), depth)
    assert.deepEqual(h.studio.getSelectionState(h.state.unitId, h.state.sheetId), selection); assert.equal(h.busy.value, false)
  } finally { h.dispose() }
})

test('a protected neighboring column allows keeping the source while rejecting expansion', async () => {
  const h = host(range(), (_model, sheet) => {
    sheet.rangeProtectionRules = [{ id: 'locked-neighbor', permissionId: 'locked-neighbor', ranges: [range(0, 0)],
      ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView' }]
  })
  try {
    const pending = h.controller.sortSelection(true)
    assert.equal(h.controller.quickSortRequest.value.canExtend, false)
    h.controller.chooseQuickSortRange('extend'); assert.ok(h.controller.quickSortRequest.value)
    h.controller.chooseQuickSortRange('keep'); await pending
    assert.deepEqual(h.values(), [['row-c', 'a'], ['row-a', 'b'], ['row-b', 'c']])
  } finally { h.dispose() }
})

test('editing the document while the choice is open rejects the old candidate without a sort record', async () => {
  const h = host()
  try {
    const pending = h.controller.sortSelection(true), before = h.values()
    h.book.getActiveSheet().getRange('E1').setValue('newer edit')
    const depth = h.history()
    h.controller.chooseQuickSortRange('extend'); await pending
    assert.deepEqual(h.values(), before); assert.equal(h.history(), depth); assert.match(h.notifications[0], /已改变/)
  } finally { h.dispose() }
})

test('owner retirement releases a pending choice and leaves other document sessions unchanged', async () => {
  const h = host()
  try {
    const before = h.values(), depth = h.history(), pending = h.controller.sortSelection(true)
    h.state.active = false; await pending
    assert.equal(h.controller.quickSortRequest.value, undefined); assert.equal(h.busy.value, false)
    assert.deepEqual(h.values(), before); assert.equal(h.history(), depth)
  } finally { h.dispose() }
})

test('ordinary sorting inside an auto-filter keeps the header and the complete record width', async () => {
  const h = host(range(1, 1, 1), (_model, sheet) => {
    sheet.cells['0:0'].value = 'Record'; sheet.cells['0:1'].value = 'Value'
    sheet.autoFilter = { range: range(0, 0, 2, 1), columns: {}, filteredRows: [] }
  })
  try {
    await h.controller.sortSelection(false)
    assert.deepEqual(h.values(), [['Record', 'Value'], ['row-b', 'b'], ['row-a', 'a']])
    assert.deepEqual(h.book.getActiveSheet().getAutoFilter().range, range(0, 0, 2, 1))
  } finally { h.dispose() }
})
