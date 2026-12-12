import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applySheetCellThreadChange } from '../src/features/sheet-workbench/sheet-cell-thread-edit.ts'
import { applySheetClearCommand } from '../src/features/sheet-workbench/sheet-clear-command.ts'
import { applySheetClipboardPastePlan, captureSheetClipboard, createSheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'

let vite, sdk
const range = (row, col) => ({ startRow: row, endRow: row, startCol: col, endCol: col })
beforeAll(async () => {
  vite = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await vite.ssrLoadModule('/packages/office-studio/src/index.ts')
}, 60_000)
afterAll(async () => { await vite?.close() })

function workbook() {
  const book = createBlankWorkbook()
  book.id = 'thread-contract'; book.calculationMode = 'manual'
  book.sheets[0].cells = { '0:0': createCell(0, 0, 'source value'), '1:1': createCell(1, 1, 'destination value') }
  return book
}

test('openCellNote delegates only to the live workbook editor and respects command locks', async t => {
  const { bindSheetCellNoteEditor } = await vite.ssrLoadModule('/packages/office-studio/src/api/sheet-cell-note-commands.ts')
  const model = workbook(), unitId = model.id, studio = new sdk.OfficeStudio({ workbook: model })
  t.onTestFinished(() => studio.dispose())
  const sheet = sdk.FOffice.newAPI(studio).getActiveWorkbook().getActiveSheet()
  const calls = [], revision = studio.getWorkbookRevision(unitId)
  assert.equal(sheet.openCellNote(1, 2), false)
  const release = bindSheetCellNoteEditor(studio, unitId, target => { calls.push(target); return true })
  assert.equal(sheet.openCellNote(1, 2), true)
  const lock = studio.acquireCommandLock([sdk.SHEET_CELL_NOTE_COMMANDS.open], { id: 'note-host', message: 'Unavailable' }, { unitId })
  try { assert.throws(() => sheet.openCellNote(1, 2), /Unavailable/) } finally { lock.dispose() }
  release()
  assert.equal(sheet.openCellNote(1, 2), false)
  assert.deepEqual(calls, [{ unitId, sheetId: model.sheets[0].id, row: 1, col: 2 }])
  assert.equal(studio.getWorkbookRevision(unitId), revision)
})

test('the legacy note visibility command preserves native content and shares worksheet history', t => {
  const model = workbook(), unitId = model.id, source = model.sheets[0], sheetId = source.id
  source.mergedRanges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }]
  const note = { row: 0, col: 0, text: 'Original', author: 'First author', visible: false,
    nativeText: '<text><r><t>Original</t></r></text>', anchor: [1, 0, 0, 0, 3, 0, 4, 0] }
  source.cellNotes = [note]
  const studio = new sdk.OfficeStudio({ workbook: model, currentUserId: 'editor' })
  t.onTestFinished(() => studio.dispose())
  const book = sdk.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet()
  const target = { unitId, sheetId, row: 0, col: 1 }
  const command = sdk.SHEET_CELL_NOTE_COMMANDS.toggleVisibility
  const originalRevision = studio.getWorkbookRevision(unitId)
  const originalHistory = studio.editor.history.units[unitId]?.undo.length ?? 0
  const run = (params = target) => studio.executeCommandSync(command, params)
  assert.equal(run({ ...target, row: 1 }), false)
  assert.equal(studio.getWorkbookRevision(unitId), originalRevision)
  const lock = studio.acquireCommandLock([command], { id: 'note-lock', message: '批注编辑暂不可用' }, { unitId })
  try { assert.throws(() => run(), /批注编辑暂不可用/) }
  finally { lock.dispose() }
  assert.equal(run(), true)
  assert.deepEqual(sheet.getCellNote(0, 1), { ...note, visible: true })
  assert.equal(studio.editor.history.units[unitId].undo.length, originalHistory + 1)
  assert.throws(() => run({ ...target, expectedRevision: originalRevision }), /历史已改变/)
  const view = studio.createWorkbenchContext(unitId, { readOnly: true })
  t.onTestFinished(() => view.dispose())
  assert.throws(() => view.executeCommandSync(command, target), /只读/)
  book.undo(); assert.deepEqual(sheet.getCellNote(0, 0), note)
  book.redo(); assert.deepEqual(sheet.getCellNote(0, 0), { ...note, visible: true })
  assert.equal(sheet.removeCellNote(0, 1), true)
  assert.equal(sheet.getCellNote(0, 0), undefined)
  book.undo(); assert.deepEqual(sheet.getCellNote(0, 1), { ...note, visible: true })
  assert.equal(studio.getWorkbookModel(unitId).sheets[0].cells['0:0'].value, 'source value')
})

test('Facade publication isolates comments, honors the whole merged area, and rejects obsolete transactions', t => {
  const model = workbook(), id = model.id, sheetId = model.sheets[0].id
  model.sheets[0].mergedRanges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }]
  const studio = new sdk.OfficeStudio({ workbook: model, currentUserId: 'author' })
  t.onTestFinished(() => studio.dispose())
  const book = sdk.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet()
  assert.equal(sheet.changeCellThread(0, 1, { kind: 'create', text: 'started' }), true)
  const root = sheet.getCellThread(0, 0)
  assert.deepEqual([root.row, root.col, root.root.text], [0, 0, 'started'])
  const expectedRevision = studio.getWorkbookRevision(id), expectedHistoryGeneration = studio.editor.history.captureSavepoint(id).generation
  assert.equal(sheet.changeCellThread(0, 0, { kind: 'reply', text: 'reply' }), true)
  assert.throws(() => studio.executeCommandSync(sdk.SHEET_CELL_THREAD_COMMANDS.change, { unitId: id, sheetId, row: 0, col: 0,
    expectedRevision, expectedHistoryGeneration, change: { kind: 'resolve', resolved: true } }), /历史已改变/)
  const readOnly = studio.createWorkbenchContext(id, { readOnly: true })
  t.onTestFinished(() => readOnly.dispose())
  const viewer = sdk.FOffice.newAPI(readOnly).getActiveWorkbook().getActiveSheet()
  assert.equal(viewer.getCellThread(0, 1).replies[0].text, 'reply')
  assert.throws(() => readOnly.executeCommandSync(sdk.SHEET_CELL_THREAD_COMMANDS.add, { unitId: id, sheetId, row: 0, col: 1 }), /只读/)
  assert.throws(() => viewer.changeCellThread(0, 1, { kind: 'resolve', resolved: true }), /只读/)
  book.undo(); assert.equal(sheet.getCellThread(0, 1).replies, undefined)
  book.redo(); assert.equal(sheet.getCellThread(0, 1).replies[0].text, 'reply')
  assert.equal(studio.getWorkbookModel(id).sheets[0].cells['0:0'].value, 'source value')
})

test('comments-only paste duplicates thread identities, cut preserves them, and clear leaves the target cell intact', () => {
  const book = workbook(), sheetId = book.sheets[0].id
  applySheetCellThreadChange(book, sheetId, 0, 0, 'author', { kind: 'create', text: 'root' })
  const thread = book.sheets[0].cellThreads[0]
  book.sheets[0].cellNotes = [{ row: 1, col: 1, author: 'Legacy', text: 'replaced', visible: false }]
  const location = (row, col) => ({ unitId: book.id, sheetId, range: range(row, col) })
  const capture = (row, col, copyType) => captureSheetClipboard(book, location(row, col), { copyType, userId: 'author' })
  const paste = (snapshot, row, col, mode) => {
    const plan = createSheetClipboardPastePlan(book, location(row, col), snapshot, mode, { userId: 'author' })
    assert.equal(plan.result.accepted, true)
    applySheetClipboardPastePlan(book, plan)
  }
  paste(capture(0, 0, 'copy'), 1, 1, 'values')
  assert.equal(book.sheets[0].cellNotes[0].text, 'replaced')
  paste(capture(0, 0, 'copy'), 1, 1, 'comments')
  const duplicate = book.sheets[0].cellThreads.find(item => item.row === 1)
  assert.notEqual(duplicate.root.id, thread.root.id)
  assert.equal(duplicate.root.author.id, thread.root.author.id)
  assert.deepEqual(book.sheets[0].cellNotes, [])
  assert.equal(book.sheets[0].cells['1:1'].value, 'source value')
  paste(capture(1, 1, 'cut'), 2, 2, 'all')
  assert.equal(book.sheets[0].cellThreads.find(item => item.row === 2).root.id, duplicate.root.id)
  assert.equal(book.sheets[0].cellThreads.some(item => item.row === 1), false)
  assert.equal(applySheetClearCommand(book.sheets[0], [range(2, 2)], 'comments', 'author'), true)
  assert.equal(book.sheets[0].cells['2:2'].value, 'source value')
  assert.deepEqual(book.sheets[0].cellThreads.map(item => item.root.id), [thread.root.id])
})


test('note size defaults belong to a studio, survive context binding and yield to native dimensions', async t => {
  const { sheetNoteSize } = await vite.ssrLoadModule('/packages/office-studio/src/rendering/spreadsheet/note-layout.ts')
  const model = workbook(), size = { width: 202, height: 96 }
  const studio = new sdk.OfficeStudio({ workbook: model, sheetsNoteUi: { defaultNoteSize: size } })
  const view = studio.createWorkbenchContext(model.id)
  t.onTestFinished(() => { view.dispose(); studio.dispose() })
  size.width = 42
  const axis = { offset: index => index * 25 }, geometry = { columns: axis, rows: axis }
  assert.deepEqual(sheetNoteSize(geometry), { width: 160, height: 72 })
  assert.deepEqual(sheetNoteSize(geometry, undefined, view.defaultNoteSize), { width: 202, height: 96 })
  assert.deepEqual(sheetNoteSize(geometry, [1, 0, 0, 0, 4, 2, 3, 1], view.defaultNoteSize), { width: 77, height: 76 })
  assert.ok(Object.isFrozen(view.defaultNoteSize))
  assert.throws(() => new sdk.OfficeStudio({ sheetsNoteUi: { defaultNoteSize: { width: NaN, height: 24 } } }), RangeError)
})
