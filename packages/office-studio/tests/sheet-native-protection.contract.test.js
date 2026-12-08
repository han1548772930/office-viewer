import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { nativeSheetRestriction, normalizeNativeSheetProtection } from '../src/domain/sheet-native-protection.ts'
import { assertNativeWorkbookChanges, canNativeCellEdit, nativeFormulaHidden, nativeRangeHasLocked } from '../src/features/sheet-protection/sheet-native-capabilities.ts'
import { legacySheetPasswordHash, verifySheetPassword } from '../src/features/sheet-protection/sheet-native-password.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { workbookFromInput } from '../src/api/model-utils.ts'
import { workbookWithPublicSheetImages } from '../src/features/sheet-images/sheet-image-public.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { planWorkbookAxisStructureCommand } from '../src/features/sheet-workbench/sheet-axis-structure-command.ts'
import { validateTask } from '../src/compute/tasks.ts'

function source() {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  sheet.cells['0:0'] = createCell(0, 0, 1); sheet.cells['0:1'] = createCell(0, 1, 2)
  setSheetCellStyleProperties(sheet.cells['0:1'], { protection: { locked: false, hidden: true } })
  sheet.nativeProtection = { version: 1, flags: { sheet: true, objects: true } }
  return { book, sheet }
}
test('native restrictions use Office defaults and do not coerce invalid public fields', () => {
  const protection = normalizeNativeSheetProtection({ version: 1, flags: { sheet: true, formatRows: false } })
  assert.equal(nativeSheetRestriction(protection, 'formatRows'), false)
  assert.equal(nativeSheetRestriction(protection, 'formatColumns'), true)
  assert.equal(nativeSheetRestriction(protection, 'selectLockedCells'), false)
  assert.equal(nativeSheetRestriction({ version: 1, flags: {} }, 'formatCells'), false)
  for (const input of [{ version: 2, flags: {} }, { version: 1, flags: { sheet: 1 } }, { version: 1, flags: {}, spinCount: -1 }]) assert.throws(() => normalizeNativeSheetProtection(input))
  let called = false
  assert.throws(() => normalizeNativeSheetProtection({ version: 1, get flags() { called = true; return {} } }))
  assert.equal(called, false)
})
test('unlocked edits coexist with locked cells, hidden formulas and formatting restrictions', () => {
  const { book, sheet } = source()
  assert.equal(canNativeCellEdit(book, sheet, 0, 0), false)
  assert.equal(canNativeCellEdit(book, sheet, 0, 1), true)
  assert.equal(nativeFormulaHidden(book, sheet, 0, 1), true)
  let next = cloneModel(book); next.sheets[0].cells['0:1'].value = 9
  assert.doesNotThrow(() => assertNativeWorkbookChanges(book, next))
  next = cloneModel(book); next.sheets[0].cells['0:0'].value = 9
  assert.throws(() => assertNativeWorkbookChanges(book, next), /锁定/)
  next = cloneModel(book); setSheetCellStyleProperties(next.sheets[0].cells['0:1'], { font: { bold: true } })
  assert.throws(() => assertNativeWorkbookChanges(book, next), /formatCells/)
  sheet.nativeProtection.flags.formatCells = false
  next.sheets[0].nativeProtection.flags.formatCells = false
  assert.doesNotThrow(() => assertNativeWorkbookChanges(book, next))
})
test('generic mutations cannot remove a credential or unlock a protected cell', () => {
  const { book } = source()
  let next = cloneModel(book); delete next.sheets[0].nativeProtection
  assert.throws(() => assertNativeWorkbookChanges(book, next), /原生保护命令/)
  next = cloneModel(book); next.sheets[0].nativeProtection.flags.formatCells = false
  assert.throws(() => assertNativeWorkbookChanges(book, next), /原生保护命令/)
  next = cloneModel(book); setSheetCellStyleProperties(next.sheets[0].cells['0:0'], { protection: { locked: false } })
  assert.throws(() => assertNativeWorkbookChanges(book, next), /撤销工作表保护/)
})

test('first text edits and clearing sparse unlocked cells do not require hyperlink permission', () => {
  const { book, sheet } = source()
  sheet.defaultStyle = { protection: { locked: false } }
  const next = cloneModel(book)
  next.sheets[0].cells['2:2'] = createCell(2, 2, 'Quarterly budget')
  assert.doesNotThrow(() => assertNativeWorkbookChanges(book, next))
  assert.doesNotThrow(() => assertNativeWorkbookChanges(next, book))

  next.sheets[0].cells['2:2'].hyperlink = { target: 'https://example.com/budget' }
  assert.throws(() => assertNativeWorkbookChanges(book, next), /insertHyperlinks/)
})

test('range password access permits sparse text edits while preserving hyperlink and outside-cell restrictions', () => {
  const { book, sheet } = source()
  sheet.nativeEditableRanges = [{ name: 'Budget', ranges: [{ startRow: 2, endRow: 2, startCol: 2, endCol: 2 }], credential: { legacyPasswordHash: '83AF' } }]
  const next = cloneModel(book)
  next.sheets[0].cells['2:2'] = createCell(2, 2, 'Quarterly budget')
  const access = (_sheet, rule) => rule.name === 'Budget'
  assert.throws(() => assertNativeWorkbookChanges(book, next), /锁定/)
  assert.doesNotThrow(() => assertNativeWorkbookChanges(book, next, false, access))
  next.sheets[0].cells['2:2'].hyperlink = { target: 'https://example.com/budget' }
  assert.throws(() => assertNativeWorkbookChanges(book, next, false, access), /insertHyperlinks/)
  next.sheets[0].cells['2:2'].hyperlink = null
  next.sheets[0].cells['2:3'] = createCell(2, 3, 'Outside budget')
  assert.throws(() => assertNativeWorkbookChanges(book, next, false, access), /锁定/)
})
test('public snapshot and detached view preserve native sheet and cell protection', () => {
  const { book, sheet } = source()
  sheet.nativeProtection.legacyPasswordHash = '83AF'
  for (const result of [workbookFromInput(workbookWithPublicSheetImages(book)), applyExcelWorkbookView(book, toExcelWorkbookView(book))]) {
    assert.deepEqual(result.sheets[0].nativeProtection, sheet.nativeProtection)
    assert.equal(canNativeCellEdit(result, result.sheets[0], 0, 1), true)
    assert.equal(nativeFormulaHidden(result, result.sheets[0], 0, 1), true)
  }
})
test('whole-axis protection resolves sparse inherited styles and empty locked cells', () => {
  const { book, sheet } = source()
  const range = { startRow: 10, endRow: 1048575, startCol: 2, endCol: 16383 }
  assert.equal(nativeRangeHasLocked(book, sheet, range), true)
  sheet.defaultStyle = { protection: { locked: false } }
  assert.equal(nativeRangeHasLocked(book, sheet, range), false)
  sheet.rowStyles = { 99: { protection: { locked: true } } }
  assert.equal(nativeRangeHasLocked(book, sheet, range), true)
})
test('allowed insertion preserves locked moved content through the certified structural plan', () => {
  const { book, sheet } = source(); sheet.nativeProtection.flags.insertRows = false
  const plan = planWorkbookAxisStructureCommand(book, sheet.id, [{ axis: 'row', kind: 'insert', start: 0, count: 1 }])
  assert.doesNotThrow(() => assertNativeWorkbookChanges(book, plan.workbook))
  plan.workbook.sheets[0].cells['1:0'].value = 99
  assert.throws(() => assertNativeWorkbookChanges(book, plan.workbook))
})
test('legacy password verifies known Office hash and incomplete modern credentials never downgrade', async () => {
  assert.equal(legacySheetPasswordHash('password'), '83AF')
  const context = { unitId: 'book', revision: 0, assertCurrent() {} }
  const client = { submit() { throw new Error('legacy password must not start a worker') } }
  assert.equal(await verifySheetPassword(client, { version: 1, flags: { sheet: true }, legacyPasswordHash: '83AF' }, 'password', context), true)
  assert.equal(await verifySheetPassword(client, { version: 1, flags: { sheet: true }, legacyPasswordHash: '83AF' }, 'wrong', context), false)
  await assert.rejects(verifySheetPassword(client, { version: 1, flags: {}, algorithmName: 'SHA-512' }, '', context), /参数不完整/)
})
test('password Worker contract rejects unknown algorithms, excess spin and wrong UTF16 length', () => {
  const task = { kind: 'officePassword', input: new Uint8Array([1, 2, 65, 0]), params: { algorithm: 'SHA-512', passwordBytes: 2, saltBytes: 2, spinCount: 300 } }
  assert.doesNotThrow(() => validateTask(task))
  for (const patch of [{ algorithm: 'SHA-999' }, { spinCount: 10000001 }, { passwordBytes: 3 }]) assert.throws(() => validateTask({ ...task, params: { ...task.params, ...patch } }))
})
