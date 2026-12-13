import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { measureSheetCellThread, measureWorkbookCellThreads } from '../src/domain/sheet-cell-threads.ts'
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

test('first response preserves a unique local mention identity only inside the addressed discussion', () => {
  const bob = { id: '{00000000-0000-4000-8000-000000000007}', userId: 'bob', providerId: 'OfficeViewer', displayName: 'bob' }
  const different = { ...bob, id: '{00000000-0000-4000-8000-000000000008}' }
  for (const people of [[bob], [bob, bob], [bob, different], [{ ...bob, providerId: 'external' }], [{ ...bob, displayName: 'Alice' }]]) {
    const book = workbook(), sheet = book.sheets[0]
    const mentions = people.map((person, index) => ({ person, id: `{00000000-0000-4000-8000-00000000000${index + 1}}`, start: index * 5, length: 4 }))
    applySheetCellThreadChange(book, sheet.id, 0, 0, 'alice', { kind: 'create', text: '@bob @bob', mentions })
    applySheetCellThreadChange(book, sheet.id, 0, 0, 'bob', { kind: 'reply', text: 'ok' })
    const author = sheet.cellThreads[0].replies[0].author
    assert.equal(author.displayName, 'bob')
    assert.equal(author.id === bob.id, people.every(person => person === bob))
    assert.notEqual(author.id, different.id)
  }
  const book = workbook(), sheet = book.sheets[0]
  applySheetCellThreadChange(book, sheet.id, 0, 0, 'alice', { kind: 'create', text: '@bob', mentions: [
    { person: bob, id: '{00000000-0000-4000-8000-000000000003}', start: 0, length: 4 },
  ] })
  applySheetCellThreadChange(book, sheet.id, 1, 1, 'bob', { kind: 'create', text: 'unrelated' })
  const local = sheet.cellThreads.find(thread => thread.row === 1).root.author
  assert.notEqual(local.id, bob.id)
  applySheetCellThreadChange(book, sheet.id, 0, 0, 'bob', { kind: 'reply', text: 'now known' })
  assert.deepEqual(sheet.cellThreads.find(thread => thread.row === 0).replies[0].author, local)
})


test('discussion bytes include one native directory across sheets and every projected person', () => {
  const id = n => `{ABCDEFAB-1234-4000-8000-${String(n).padStart(12, '0')}}`
  const author = { id: id(1), displayName: '李' }
  const thread = { row: 0, col: 0, resolved: false, root: { id: id(2), text: '@李', author,
    mentions: [{ id: id(3), person: { ...author }, start: 0, length: 2 }] } }
  const other = { row: 1, col: 0, resolved: false, root: { id: id(4), text: '😀', author } }
  const person = 110 + 38 + 3, first = 200 + 4 + 150 + 2 * person
  assert.deepEqual(measureSheetCellThread(thread), { bytes: first, messages: 1 })
  const sheets = [{ cellThreads: [thread] }, { cellThreads: [other] }]
  const total = first + 200 + 4 + 2 * person
  assert.deepEqual(measureWorkbookCellThreads(sheets), { bytes: total, people: 1, messages: 2 })
  other.root.author = { ...author, id: id(5) }
  assert.deepEqual(measureWorkbookCellThreads(sheets), { bytes: total + person, people: 2, messages: 2 })
})

async function threadEditor(t) {
  const { executeSheetCellThreadEdit, readSheetCellThreadForEditor, SHEET_CELL_THREAD_COMMANDS: commands } =
    await vite.ssrLoadModule('/packages/office-studio/src/api/sheet-cell-thread-commands.ts')
  const model = workbook(), unitId = model.id, sheetId = model.sheets[0].id
  const api = new sdk.OfficeStudio({ workbook: model, bindServerIdentityOnFirstLogin: true })
  t.onTestFinished(() => api.dispose())
  const target = () => Object.freeze({ unitId, sheetId, row: 0, col: 0, expectedRevision: api.getWorkbookRevision(unitId),
    expectedUserId: api.currentUserId, expectedHistoryGeneration: api.editor.history.captureSavepoint(unitId).generation })
  const read = () => readSheetCellThreadForEditor(api, target())
  const save = (change, current = () => true, prior = read()) => executeSheetCellThreadEdit(api, target(), prior, change, current)
  return { api, target, read, save, commands, history: () => api.editor.history.units[unitId].undo.length }
}

test('editor distinguishes a cancelled empty read and rejects a changed principal after a successful read', async t => {
  const { api, read, commands } = await threadEditor(t)
  assert.equal(read(), undefined)
  const cancel = api.events.addEvent('BeforeCommandExecute', event => { if (event.id === commands.read) event.cancel = true })
  assert.equal(read(), false)
  cancel.dispose()
  api.events.addEvent('CommandExecuted', event => { if (event.id === commands.read) api.bindAuthenticatedServerIdentity('next') })
  assert.equal(read(), false)
  assert.equal(api.currentUserId, 'next')
})

test('thread editor requires the entire prior message and rejects a stale body even with the same root id', async t => {
  const { api, read, commands, save, target, history } = await threadEditor(t)
  assert.equal(save({ kind: 'create', text: 'initial' }), 'saved')
  const prior = read(), count = history()
  const mutate = api.events.addEvent('CommandExecuted', event => {
    if (event.id !== commands.read) return
    mutate.dispose()
    api.getWorkbookModel(target().unitId).sheets[0].cellThreads[0].root.text = 'changed during read'
  })
  assert.equal(read(), false)
  assert.throws(() => save({ kind: 'reply', text: 'invalid' }, () => true, prior), /会话已失效/)
  assert.equal(history(), count)
  assert.equal(read().replies, undefined)
})

test('editor cancellation preserves history and a retried reply gets its own receipt without leaking owner data', async t => {
  const { api, commands, history, save, read } = await threadEditor(t)
  const before = history(), create = { kind: 'create', text: 'draft' }
  const cancel = api.events.addEvent('BeforeCommandExecute', event => { if (event.id === commands.change) event.cancel = true })
  assert.equal(save(create), 'rejected')
  cancel.dispose()
  assert.equal(history(), before)
  let current = true
  const replace = api.events.addEvent('BeforeCommandExecute', event => { if (event.id === commands.change) current = false })
  assert.throws(() => save(create, () => current), /会话已失效/)
  replace.dispose()
  assert.equal(history(), before)
  const seen = []
  api.events.addEvent('CommandExecuted', event => { if (event.id === commands.change) seen.push(event.params) })
  assert.equal(save(create), 'saved')
  assert.equal(save({ kind: 'reply', text: 'second' }), 'saved')
  assert.equal(read().replies[0].text, 'second')
  assert.equal(seen[1].expectedRevision, seen[0].expectedRevision + 1)
  assert.equal('current' in seen[0] || 'receipt' in seen[0], false)
  assert.equal(history(), before + 2)
})

for (const phase of ['settled', 'executed']) test(`thread editor will not adopt a later ${phase} observer's history entry`, async t => {
  const { api, commands, history, save, read, target } = await threadEditor(t)
  const before = history()
  let done = false
  const advance = () => {
    if (done) return
    done = true
    api.executeCommandSync(commands.change, { ...target(), change: { kind: 'reply', text: 'next owner' } })
  }
  if (phase === 'settled') {
    const release = api.editor.history.onSettled(advance, error => { throw error })
    t.onTestFinished(release)
  } else api.events.addEvent('CommandExecuted', event => { if (event.id === commands.change) advance() })
  assert.equal(save({ kind: 'create', text: 'original' }), 'stale')
  assert.equal(history(), before + 2)
  assert.equal(read().replies[0].text, 'next owner')
})


test('unused native identities survive parser, Facade and block snapshots without becoming editor identities', async t => {
  const { normalizeWorkbook } = await vite.ssrLoadModule('/packages/office-studio/src/parser/workbookNormalizer.ts')
  const { workbookFromInput } = await vite.ssrLoadModule('/packages/office-studio/src/api/model-utils.ts')
  const { workbookDataToSnapshotJson, snapshotJsonToWorkbookData } = await vite.ssrLoadModule('/packages/office-studio/src/api/office-snapshot-json.ts')
  const raw = { id: 'abcdefab-1234-4000-8000-000000000001', displayName: 'editor', userId: 'editor', providerId: 'OfficeViewer' }
  const person = { ...raw, id: `{${raw.id.toUpperCase()}}` }
  const model = normalizeWorkbook({ format: 'xlsx', parserVersion: 'fixture', fileName: 'people.xlsx',
    payload: { data: { nativeThreadPeople: [raw], sheets: [{ name: 'Data', cells: [] }] } } }, 'directory')
  assert.deepEqual(model.metadata.nativeThreadPeople, [person])
  const studio = new sdk.OfficeStudio({ workbook: model, currentUserId: 'editor' })
  t.onTestFinished(() => studio.dispose())
  const book = sdk.FOffice.newAPI(studio).getActiveWorkbook(), snapshot = book.getSnapshot()
  const restored = workbookFromInput(snapshotJsonToWorkbookData(workbookDataToSnapshotJson(snapshot)))
  snapshot.metadata.nativeThreadPeople[0].userId = 'changed'
  assert.deepEqual(book.save().metadata.nativeThreadPeople, [person])
  assert.deepEqual(restored.metadata.nativeThreadPeople, [person])
  const sheet = restored.sheets[0]
  assert.equal(sheet.cellThreads?.length ?? 0, 0)
  assert.equal(applySheetCellThreadChange(restored, sheet.id, 0, 0, 'editor', { kind: 'create', text: 'Hello' }), true)
  assert.notEqual(sheet.cellThreads[0].root.author.id, person.id)
  assert.throws(() => applySheetCellThreadChange(restored, sheet.id, 1, 0, 'editor', { kind: 'create', text: '@x', mentions: [
    { id: crypto.randomUUID(), person: { ...person, displayName: 'different' }, start: 0, length: 2 },
  ] }), /GUID/)
  assert.equal(sheet.cellThreads.length, 1)
  const withReference = measureWorkbookCellThreads(restored.sheets)
  assert.deepEqual(measureWorkbookCellThreads(restored.sheets, [sheet.cellThreads[0].root.author]), withReference)
  assert.equal(measureWorkbookCellThreads(restored.sheets, [person]).people, 2)
  for (const invalid of [[person, raw], [null], [{ ...person, providerId: '汉'.repeat(1366) }], [{ ...person, canEdit: true }], null]) {
    assert.throws(() => workbookFromInput({ ...model, metadata: { nativeThreadPeople: invalid } }))
  }
  assert.equal(Object.hasOwn(workbookFromInput({ ...model, metadata: { nativeThreadPeople: [] } }).metadata, 'nativeThreadPeople'), false)
})
