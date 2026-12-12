import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { applySheetViewClearCommand } from '../src/features/sheet-workbench/sheet-clear-command.ts'
import { applySheetViewMergeCommand } from '../src/features/sheet-workbench/sheet-merge-command.ts'
import { activeArrayFormulaRange, assertFormulaSpillAxisEdit, assertFormulaSpillCellShift, formulaSpillContentConflict, sheetFormulaSpillRanges, formulaSpillEditorKey } from '../src/features/sheet-workbench/sheet-formula-spill-protection.ts'

import { fixedArrayLayoutIndex } from '../src/features/sheet-workbench/sheet-fixed-array-index.ts'

const anchor = { startRow: 2, endRow: 2, startCol: 2, endCol: 2 }
const child = { startRow: 3, endRow: 3, startCol: 2, endCol: 2 }
const entire = { startRow: 2, endRow: 3, startCol: 2, endCol: 2 }
function fixture(kind) {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0], formula = '=SEQUENCE(2)'
  const metadata = kind === 'fixed' ? { nativeFormula: { type: 'array', formula, fixed: { rows: 2, columns: 1 } } }
    : kind === 'unresolved' ? { unresolvedNativeFormula: { type: 'array', formula, footprint: { rows: 2, columns: 1 } } }
      : { formulaSpill: { version: 1, rows: 2, columns: 1 } }
  sheet.cells['2:2'] = { ...createCell(2, 2, 1), formula, metadata }
  sheet.cells['3:2'] = { ...createCell(3, 2, 2), metadata: { formulaSpillOwner: { version: 1, sheetId: sheet.id, row: 2, column: 2, rowOffset: 1, columnOffset: 0 } } }
  return toExcelWorkbookView(workbook).sheets[0]
}
for (const kind of ['dynamic', 'fixed', 'unresolved']) {
  test(`${kind} array view guards use A1 cell keys and reject partial clear or merge atomically`, () => {
    const view = fixture(kind), before = structuredClone(view)
    assert.deepEqual(sheetFormulaSpillRanges(view), [entire])
    assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
    assert.deepEqual(activeArrayFormulaRange(view, 'C3'), entire)
    assert.deepEqual(activeArrayFormulaRange(view, 'C4'), entire)
    assert.throws(() => applySheetViewClearCommand(view, [child], 'content'), /数组公式|动态数组/)
    assert.deepEqual(view, before)
    assert.throws(() => applySheetViewMergeCommand(view, [entire], { kind: 'merge', mode: 'all', defaultMerge: true, isForceMerge: true }), /数组公式/)
    assert.deepEqual(view, before)
    if (kind !== 'dynamic') {
      assert.throws(() => applySheetViewClearCommand(view, [anchor], 'content'), /数组公式/)
      assert.deepEqual(view, before)
    }
    applySheetViewClearCommand(view, [entire], 'content')
    assert.ok(!view.cells.C3?.formula)
    assert.deepEqual(sheetFormulaSpillRanges(view), [])
  })
}
test('a stale calculated child does not block an ordinary view clear', () => {
  const view = fixture('dynamic')
  delete view.cells.C3.formula
  applySheetViewClearCommand(view, [child], 'content')
  assert.ok(!view.cells.C4?.value)
})

test('array guides and editor redirects discard stale owners, blocked spills and invalid footprints', () => {
  for (const change of [
    view => { delete view.cells.C3 },
    view => { view.cells.C3.value = '#SPILL!' },
    view => { view.cells.C3.metadata.formulaSpillBlocked = view.cells.C3.formula },
    view => { view.cells.C3.metadata.formulaError = '#SPILL!' },
    view => { view.cells.C4.metadata.formulaSpillOwner.sheetId = 'other' },
    view => { view.cells.C4.metadata.formulaSpillOwner.rowOffset = 2 },
    view => { view.cells.C3.metadata.formulaSpill.rows = 1 },
    view => { view.cells.C3.metadata.formulaSpill.columns = 16384 },
  ]) {
    const view = fixture('dynamic')
    change(view)
    assert.equal(activeArrayFormulaRange(view, 'C4'), undefined)
    assert.equal(formulaSpillEditorKey(view, 'C4'), 'C4')
  }
})
test('legacy owners without dimensions keep editing support without guessing an array outline', () => {
  const view = fixture('dynamic')
  view.cells = new Proxy(view.cells, { ownKeys() { throw new Error('unexpected sheet scan') } })
  assert.deepEqual(activeArrayFormulaRange(view, 'C4'), entire)
  delete view.cells.C3.metadata.formulaSpill
  assert.equal(activeArrayFormulaRange(view, 'C4'), undefined)
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
})

test('a layout can resolve unmaterialized fixed cells without enumerating or manufacturing children', () => {
  const view = fixture('fixed')
  delete view.cells.C4
  const layout = fixedArrayLayoutIndex()
  layout.add(view.cells.C3, 2, 2)
  layout.publish(view.cells)
  assert.deepEqual(activeArrayFormulaRange(view, 'C4'), entire)
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
  assert.equal(formulaSpillEditorKey(view, 'D4'), 'D4')
  assert.equal(view.cells.C4, undefined)
  view.cells.C3.value = '#SPILL!'
  assert.equal(activeArrayFormulaRange(view, 'C4'), undefined)
  view.cells.C3.value = 1
  view.cells.C3.metadata.nativeFormula.fixed.rows = 1
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C4')
  delete view.cells.C3
  assert.equal(activeArrayFormulaRange(view, 'C4'), undefined)
})
test('ambiguous fixed footprints and a subsequent empty layout discard prior redirects', () => {
  const view = fixture('fixed')
  delete view.cells.C4
  const first = fixedArrayLayoutIndex()
  first.add(view.cells.C3, 2, 2); first.publish(view.cells)
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
  fixedArrayLayoutIndex().publish(view.cells)
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C4')
  const second = fixedArrayLayoutIndex()
  view.cells.C2 = structuredClone(view.cells.C3)
  view.cells.C2.metadata.nativeFormula.fixed.rows = 3
  second.add(view.cells.C2, 1, 2); second.add(view.cells.C3, 2, 2); second.publish(view.cells)
  assert.equal(activeArrayFormulaRange(view, 'C4'), undefined)
})


test('sparse dynamic output protects commands before first paint and redirects after layout', () => {
  const view = fixture('dynamic')
  delete view.cells.C4
  const original = structuredClone(view)
  assert.deepEqual(formulaSpillContentConflict(view, [child]), { version: 1, sheetId: view.id, row: 2, column: 2, rowOffset: 1, columnOffset: 0 })
  assert.throws(() => applySheetViewClearCommand(view, [child], 'content'), /动态数组/)
  assert.deepEqual(view, original)
  const layout = fixedArrayLayoutIndex()
  layout.add(view.cells.C3, 2, 2); layout.publish(view.cells)
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
  assert.deepEqual(activeArrayFormulaRange(view, 'C4'), entire)
  assert.equal(formulaSpillContentConflict(view, [child, anchor]), undefined)
  view.cells.C3.metadata.formulaSpill.rows = 3
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C4')
  assert.equal(view.cells.C4, undefined)
})

test('blocked and shrunk arrays do not keep stale owners in the command footprint', () => {
  for (const update of [cell => { cell.metadata.formulaSpill.rows = 1 }, cell => { cell.value = '#SPILL!' },
    cell => { cell.metadata.formulaSpillBlocked = cell.formula }, cell => { cell.metadata.formulaError = '#SPILL!' }]) {
    const view = fixture('dynamic')
    update(view.cells.C3)
    assert.deepEqual(sheetFormulaSpillRanges(view), [])
    assert.equal(formulaSpillContentConflict(view, [child]), undefined)
    assert.equal(formulaSpillEditorKey(view, 'C4'), 'C4')
  }
})

for (const content of [{ value: '0' }, { value: '', image: { id: 'authored' } }, { value: '', richText: [{ text: 'X' }] }, { value: '', formula: '=1' }]) {
  test(`dynamic spill cache does not hide independent author data ${JSON.stringify(content)}`, () => {
    const view = fixture('dynamic'), layout = fixedArrayLayoutIndex()
    layout.add(view.cells.C3, 2, 2); layout.publish(view.cells)
    view.cells.C4 = content
    assert.equal(formulaSpillEditorKey(view, 'C4'), 'C4')
    assert.equal(formulaSpillContentConflict(view, [child]), undefined)
    assert.deepEqual(sheetFormulaSpillRanges(view), [])
    view.cells.C4 = { value: '', bold: true }
    assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
    assert.deepEqual(sheetFormulaSpillRanges(view), [entire])
  })
}

test('a physical cached scalar inside a native fixed array still belongs to its anchor', () => {
  const view = fixture('fixed'), layout = fixedArrayLayoutIndex()
  layout.add(view.cells.C3, 2, 2); layout.publish(view.cells)
  view.cells.C4 = { value: '2' }
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
  assert.deepEqual(sheetFormulaSpillRanges(view), [entire])
  assert.throws(() => applySheetViewClearCommand(view, [child], 'content'), /数组公式/)
})


for (const axis of ['row', 'column']) test(`inserting a ${axis} cannot shift sparse array output off the grid`, () => {
  const row = axis === 'row' ? 1048574 : 0, col = axis === 'column' ? 16382 : 0
  const cell = { ...createCell(row, col, 1), formula: '=SEQUENCE(2,2)', metadata: { formulaSpill: { version: 1, rows: 2, columns: 2 } } }
  const sheet = { id: 's', cells: { [`${row}:${col}`]: cell } }
  assert.throws(() => assertFormulaSpillAxisEdit(sheet, { axis, kind: 'insert', start: 0, count: 1 }), /移出工作表/)
  assert.doesNotThrow(() => assertFormulaSpillAxisEdit(sheet, { axis, kind: 'delete', start: 0, count: 1 }))
})


test('layout drops the full cached dynamic guide when another output has an author, without scanning on selection', () => {
  const view = fixture('dynamic')
  view.cells.C3.metadata.formulaSpill.rows = 4
  view.cells.C6 = { value: '', image: { id: 'independent' } }
  let selecting = false
  view.cells = new Proxy(view.cells, { ownKeys(target) {
    if (selecting) throw new Error('unexpected selection scan')
    return Reflect.ownKeys(target)
  } })
  const publish = () => {
    selecting = false
    const layout = fixedArrayLayoutIndex()
    layout.add(view.cells.C3, 2, 2)
    layout.publish(view.cells, key => ({ row: Number(key.slice(1)) - 1, column: 2 }))
    selecting = true
  }
  publish()
  for (const address of ['C3', 'C4', 'C5', 'C6']) {
    assert.equal(activeArrayFormulaRange(view, address), undefined)
    assert.equal(formulaSpillEditorKey(view, address), address)
  }
  view.cells.C6 = { value: '', bold: true }
  publish()
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
  assert.equal(formulaSpillEditorKey(view, 'C5'), 'C3')
  assert.deepEqual(activeArrayFormulaRange(view, 'C6'), { ...entire, endRow: 5 })
})

for (const axis of ['row', 'column']) test(`cell shift checks the sparse ${axis} tail only in the affected band`, () => {
  const row = axis === 'row' ? 1048573 : 0, col = axis === 'column' ? 16381 : 0
  const cell = { ...createCell(row, col, 1), formula: '=SEQUENCE(2,2)', metadata: { formulaSpill: { version: 1, rows: 2, columns: 2 } } }
  const sheet = { id: 's', cells: { [`${row}:${col}`]: cell } }
  const edit = { kind: 'insert', axis, start: 1, count: 2, bandStart: 0, bandEnd: 1 }
  assert.throws(() => assertFormulaSpillCellShift(sheet, edit), /移出工作表/)
  assert.throws(() => assertFormulaSpillCellShift(sheet, { ...edit, bandStart: 1 }), /拆开/)
  for (const patch of [{ count: 1 }, { bandStart: 2, bandEnd: 3 }, { kind: 'delete' }]) {
    assert.doesNotThrow(() => assertFormulaSpillCellShift(sheet, { ...edit, ...patch }))
  }
})

for (const kind of ['fixed', 'dynamic']) test(`stale markers yield to a published ${kind} owner, but conflicting live owners never redirect`, () => {
  const view = fixture(kind), layout = fixedArrayLayoutIndex()
  const stale = view.cells.C4.metadata.formulaSpillOwner
  stale.row = 1
  stale.rowOffset = 2
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C4')
  layout.add(view.cells.C3, 2, 2)
  layout.publish(view.cells)
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
  assert.deepEqual(activeArrayFormulaRange(view, 'C4'), entire)
  view.cells.C2 = { formula: '=SEQUENCE(3)', value: '1' }
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C4')
  assert.equal(activeArrayFormulaRange(view, 'C4'), undefined)
  stale.sheetId = 'gone'
  assert.equal(formulaSpillEditorKey(view, 'C4'), 'C3')
})
