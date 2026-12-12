import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook } from '../src/domain/model.ts'

let vite, OfficeStudio, executeSheetCellNoteEdit, readSheetCellNoteForEditor, commands
beforeAll(async () => {
  vite = await createServer({ configFile: './vite.config.ts', server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await vite.ssrLoadModule('/packages/office-studio/src/index.ts'))
  ;({ executeSheetCellNoteEdit, readSheetCellNoteForEditor, SHEET_CELL_NOTE_COMMANDS: commands } = await vite.ssrLoadModule('/packages/office-studio/src/api/sheet-cell-note-commands.ts'))
})
afterAll(async () => { await vite?.close() })
function fixture() {
  const model = createBlankWorkbook(), unitId = model.id = 'notes', sheetId = model.activeSheetId = model.sheets[0].id = 'grid'
  model.calculationMode = 'manual'
  model.sheets[0].mergedRanges = [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }]
  model.sheets[0].cellNotes = [
    { row: 0, col: 0, author: 'A', text: 'first', visible: true },
    { row: 1, col: 1, author: 'B', text: 'second', visible: false, anchor: [2, 4, 1, 0, 4, 4, 5, 0] },
  ]
  const api = new OfficeStudio({ workbook: model, bindServerIdentityOnFirstLogin: true })
  const target = () => ({ unitId, sheetId, row: 1, col: 1, expectedRevision: api.getWorkbookRevision(unitId),
    expectedUserId: api.currentUserId, expectedHistoryGeneration: api.editor.history.captureSavepoint(unitId).generation })
  return { api, target, notes: () => api.getWorkbookModel(unitId).sheets[0].cellNotes,
    count: () => api.editor.history.units[unitId].undo.length,
    save: (text, current = () => true) => executeSheetCellNoteEdit(api, target(), { text }, current) }
}

test('original set command returns a receipt for each independent burst and only updates the exact merged anchor', () => {
  const h = fixture(), seen = [], before = h.count()
  try {
    h.api.events.addEvent('CommandExecuted', event => { if (event.id === commands.set) seen.push(event.params) })
    const old = h.target()
    assert.equal(h.save('one'), 'saved')
    assert.throws(() => executeSheetCellNoteEdit(h.api, old, { text: 'stale' }, () => true))
    assert.equal(h.save('two'), 'saved')
    assert.equal(h.count(), before + 2)
    assert.equal(seen.length, 2)
    assert.equal(seen[1].expectedRevision, old.expectedRevision + 1)
    assert.deepEqual(h.notes().map(n => [n.author, n.text]), [['A', 'first'], ['B', 'two']])
    assert.deepEqual(h.notes()[1].anchor, [2, 4, 1, 0, 4, 4, 5, 0])
    assert.equal(executeSheetCellNoteEdit(h.api, h.target(), undefined, () => true), 'saved')
    assert.deepEqual(h.notes().map(n => n.text), ['first'])
    assert.equal(h.api.executeCommandSync(commands.set, { ...h.target(), row: 0, col: 0, change: { text: 'public' } }), true)
  } finally { h.api.dispose() }
})

test('a cancellation, replaced owner or changed identity during dispatch cannot publish a late draft', () => {
  for (const reason of ['cancel', 'replace', 'user']) {
    const h = fixture(), before = h.count()
    let current = true
    try {
      h.api.events.addEvent('BeforeCommandExecute', event => {
        if (event.id !== commands.set) return
        if (reason === 'cancel') event.cancel = true
        if (reason === 'replace') current = false
        if (reason === 'user') h.api.bindAuthenticatedServerIdentity('other')
      })
      if (reason === 'cancel') assert.equal(h.save('late'), 'rejected')
      else assert.throws(() => h.save('late', () => current))
      assert.equal(h.count(), before)
      assert.equal(h.notes()[1].text, 'second')
    } finally { h.api.dispose() }
  }
})

test('a listener appending another edit cannot turn its newer savepoint into a note receipt', () => {
  const h = fixture(), before = h.count()
  try {
    h.api.events.addEvent('CommandExecuted', event => {
      if (event.id === commands.set) h.api.executeCommandSync(commands.toggleVisibility, { ...h.target(), row: 0, col: 0 })
    })
    assert.equal(h.save('saved'), 'stale')
    assert.equal(h.count(), before + 2)
    assert.deepEqual(h.notes().map(n => [n.text, n.visible]), [['first', false], ['saved', false]])
  } finally { h.api.dispose() }
})


test('size-only writes use the original note command, reject malformed anchors and preserve note content', () => {
  const h = fixture()
  try {
    const anchor = [2, 4, 1, 0, 5, 12, 6, 17], initial = h.count()
    const edit = value => executeSheetCellNoteEdit(h.api, h.target(), { text: 'second', anchor: value }, () => true)
    assert.equal(edit(anchor), 'saved')
    assert.deepEqual(h.notes()[1].anchor, anchor)
    assert.equal(h.notes()[1].text, 'second')
    assert.equal(h.notes()[1].author, 'B')
    assert.throws(() => edit([2, 4, 1, 0, 1, 12, 6, 17]))
    assert.equal(h.count(), initial + 1)
    assert.deepEqual(h.notes()[1].anchor, anchor)
  } finally { h.api.dispose() }
})

test('editor read discards the previous identity’s payload, including an empty cell, after CommandExecuted', () => {
  for (const point of [{ row: 0, col: 0 }, { row: 3, col: 3 }]) {
    const h = fixture()
    try {
      const target = Object.freeze({ ...h.target(), ...point })
      assert.equal(readSheetCellNoteForEditor(h.api, target)?.text, point.row ? undefined : 'first')
      const listener = h.api.events.addEvent('CommandExecuted', event => {
        if (event.id === commands.read) { listener.dispose(); h.api.bindAuthenticatedServerIdentity('successor') }
      })
      assert.equal(readSheetCellNoteForEditor(h.api, target), false)
      assert.equal(h.api.currentUserId, 'successor')
    } finally { h.api.dispose() }
  }
})

test('sparse anchors are rejected before equality with the existing note or assignment to a blank cell', () => {
  const h = fixture(), before = h.count()
  try {
    const anchor = h.notes()[1].anchor.slice()
    delete anchor[1]
    for (const point of [{ row: 1, col: 1 }, { row: 5, col: 5 }]) {
      assert.throws(() => h.api.executeCommandSync(commands.set, { ...h.target(), ...point, change: { text: 'second', anchor } }))
    }
    assert.equal(h.count(), before)
  } finally { h.api.dispose() }
})
