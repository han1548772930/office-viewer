import { assert, test } from 'vitest'
import { computed, effectScope, nextTick, ref, watch } from 'vue'
import { observeSheetViewSnapshot, rawSheetViewSnapshot, sheetViewSnapshotRevision } from '../src/components/spreadsheet/sheet-view-snapshot.ts'
import type { ExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

function workbook(): ExcelWorkbookView {
  return { name: 'publication', activeSheetId: 'main', sheets: [{ id: 'main', name: 'Sheet1', rowCount: 20,
    columnCount: 10, cells: { A1: { value: 'source', authoredStyle: { font: { bold: true } } } } }] }
}

test('a returned snapshot observes host value, nested style, insertion and deletion edits', async () => {
  const source = workbook(), view = ref(observeSheetViewSnapshot(source)), revisions: number[] = [], scope = effectScope()
  scope.run(() => watch(() => sheetViewSnapshotRevision(view.value), version => revisions.push(version!)))
  try {
    view.value.sheets[0]!.cells.A1!.value = 'edited'
    await nextTick()
    view.value.sheets[0]!.cells.A1!.authoredStyle!.font!.bold = false
    view.value.sheets[0]!.cells.B2 = { value: 'inserted' }
    await nextTick()
    delete view.value.sheets[0]!.cells.A1
    await nextTick()
    assert.equal(revisions.length, 3)
    assert.ok(revisions[2]! > revisions[1]! && revisions[1]! > revisions[0]!)
    assert.deepEqual(source.sheets[0]!.cells, { B2: { value: 'inserted' } })
  } finally { scope.stop() }
})

test('observing a large publication subscribes once without walking cell data', () => {
  const source = workbook()
  let reads = 0
  Object.defineProperty(source.sheets[0], 'cells', { configurable: true, enumerable: true,
    get() { reads++; return {} } })
  const view = ref(observeSheetViewSnapshot(source)), scope = effectScope()
  try {
    scope.run(() => watch(() => sheetViewSnapshotRevision(view.value), () => {}))
    assert.equal(reads, 0, 'accepting the model echo must not visit even the cell map')
    assert.equal(rawSheetViewSnapshot(view.value), source)
  } finally { scope.stop() }
})

test('JSON and detached structured copies contain only the workbook, without observer state', () => {
  const raw = workbook(), expected = structuredClone(raw), view = observeSheetViewSnapshot(raw)
  assert.deepEqual(JSON.parse(JSON.stringify(view)), expected)
  assert.deepEqual(structuredClone(rawSheetViewSnapshot(view)), expected)
  assert.deepEqual(Object.keys(view), Object.keys(expected))
  assert.equal(view.sheets[0], view.sheets[0], 'nested identities remain stable')
})

test('host computed values and replacement arrays observe future in-place updates', async () => {
  const view = ref(observeSheetViewSnapshot(workbook()))
  const text = computed(() => view.value.sheets.map(sheet => sheet.name).join(','))
  assert.equal(text.value, 'Sheet1')
  view.value.sheets.push({ id: 'next', name: 'Next', cells: {}, rowCount: 10, columnCount: 10 })
  assert.equal(text.value, 'Sheet1,Next')
  view.value.sheets[1]!.name = 'Renamed'
  assert.equal(text.value, 'Sheet1,Renamed')
  view.value.sheets.splice(0, 1)
  assert.equal(text.value, 'Renamed')
  await nextTick()
})

test('equal assignments and unsuccessful deletions do not issue a new revision', () => {
  const view = observeSheetViewSnapshot(workbook()), initial = sheetViewSnapshotRevision(view)
  view.sheets[0]!.cells.A1!.value = 'source'
  delete view.sheets[0]!.cells.missing
  assert.equal(sheetViewSnapshotRevision(view), initial)
  Object.defineProperty(view.sheets[0]!.cells, 'B2', { configurable: true, enumerable: true, writable: true, value: { value: 'defined' } })
  assert.ok(sheetViewSnapshotRevision(view)! > initial!)
  assert.equal(rawSheetViewSnapshot(view).sheets[0]!.cells.B2!.value, 'defined')
})

test('a later publication releases the previous subscription and external DTOs retain deep-watch eligibility', async () => {
  const first = observeSheetViewSnapshot(workbook()), view = ref(first), revisions: number[] = [], scope = effectScope()
  scope.run(() => watch(() => sheetViewSnapshotRevision(view.value), version => revisions.push(version!)))
  try {
    view.value = observeSheetViewSnapshot(workbook())
    await nextTick()
    first.sheets[0]!.cells.A1!.value = 'stale edit'
    await nextTick()
    assert.deepEqual(revisions, [])
    view.value.sheets[0]!.cells.A1!.value = 'current edit'
    await nextTick()
    assert.equal(revisions.length, 1)
    assert.equal(sheetViewSnapshotRevision(ref(workbook()).value), undefined)
  } finally { scope.stop() }
})
