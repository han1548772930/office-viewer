import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'

// Deferred command/input/history regressions; browser focus/IME and DOCX
// external reopening remain part of the complete validation phase.
let server, sdk, helpers
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false, watch: null }, appType: 'custom', logLevel: 'error' })
  const paths = ['index', 'features/document/model/document-model', 'features/document/model/document-input-session',
    'features/document/notes/document-note-editing', 'features/document/notes/document-note-references', 'features/document/model/document-story-blocks']
  const modules = await Promise.all(paths.map(path => server.ssrLoadModule(`/packages/office-studio/src/${path}.ts`)))
  sdk = modules[0]; helpers = Object.assign({}, ...modules.slice(1))
})
afterAll(async () => { await server?.close() })

const headerHost = { kind: 'story', sectionId: 'first', story: 'header' }
const at = (blockId, offset) => ({ anchor: { blockId, offset }, focus: { blockId, offset } })
function runtime(t) {
  const model = sdk.createBlankDocument(); model.id = 'note-input-owner'
  model.blocks = [{ ...helpers.createParagraph('abcdef'), id: 'source' }, { ...helpers.createParagraph('Other input'), id: 'other' }]
  helpers.insertDocumentNote(model, at('source', 3), 'footnote', { noteId: 'moving', text: 'Moving note', customMark: '※' })
  helpers.insertDocumentNote(model, at('other', 6), 'footnote', { noteId: 'unrelated', text: 'Another note' })
  const header = helpers.projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [{ ...helpers.createParagraph('Header'), id: 'header' }] }).content
  model.sectionHeaderFooters = { first: { header: 'Header', storyContent: { header }, linkToPrevious: false } }
  const studio = new sdk.OfficeStudio({ document: model, initialFormulaComputing: sdk.CalculationMode.NO_CALCULATION })
  t.onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const select = (selection, host, stored = false) => studio.documentInput.select(model.id, helpers.documentInputLocation(selection, undefined, host, stored), 0)
  const move = () => studio.executeDocumentNoteCommand(model.id, { type: 'move', kind: 'footnote', noteId: 'moving',
    destination: { blockId: 'header', offset: 2, host: headerHost } })
  return { studio, model, select, move, input: () => studio.documentInput.get(model.id), history: () => studio.editor.history.units[model.id] }
}

for (const origin of ['no-session', 'reference-caret', 'reference-selection', 'note-body']) test(`moving from ${origin} selects the real destination host`, t => {
  const h = runtime(t), source = helpers.documentNoteReferenceRecords(h.model).find(entry => entry.note.id === 'moving')
  if (origin === 'no-session') h.studio.documentInput.clear()
  else if (origin === 'note-body') {
    const block = h.model.footnotes.moving.content.blocks[0]
    h.select(at(block.id, 2), { kind: 'note', noteKind: 'footnote', noteId: 'moving' }, true)
  } else {
    const end = { ...source.point, offset: source.offset + source.run.text.length }
    h.select({ anchor: { ...source.point, pageAffinity: 0, bidiAffinity: 'leading' },
      focus: { ...(origin === 'reference-caret' ? source.point : end), pageAffinity: 0, bidiAffinity: 'leading' } }, source.host)
  }
  const result = h.move()
  assert.equal(result.changed, true); assert.equal(result.selectionCurrent, true)
  assert.deepEqual(result.host, headerHost); assert.equal(result.selection.anchor.blockId, 'header')
  assert.deepEqual(h.input().location.host, headerHost)
  assert.deepEqual(h.input().location.selection, result.selection)
  assert.equal(h.input().modelRevision, 1); assert.equal(h.history().undo.at(-1).label, '移动注释')
  assert.equal(h.history().undo.length, 1)
  h.studio.undo('document', h.model.id)
  assert.equal(helpers.documentNoteReferenceRecords(h.studio.getDocumentModel(h.model.id)).find(entry => entry.note.id === 'moving').block.id, 'source')
  h.studio.redo('document', h.model.id)
  assert.deepEqual(helpers.documentNoteReferenceRecords(h.studio.getDocumentModel(h.model.id)).find(entry => entry.note.id === 'moving').host, headerHost)
})

for (const origin of ['other-body', 'other-note']) test(`moving a note preserves an unrelated ${origin} input session`, t => {
  const h = runtime(t)
  if (origin === 'other-body') h.select(at('other', 1))
  else h.select(at(h.model.footnotes.unrelated.content.blocks[0].id, 1), { kind: 'note', noteKind: 'footnote', noteId: 'unrelated' }, true)
  const location = structuredClone(h.input().location), generation = h.input().generation
  const result = h.move()
  assert.equal(result.changed, true); assert.equal(result.selectionCurrent, true)
  assert.deepEqual(h.input().location, location)
  assert.equal(h.input().generation, generation + 1)
  assert.deepEqual(result.host, location.host)
  assert.deepEqual(result.selection, location.selection)
})

test('a CommandExecuted observer that moves the caret prevents stale focus restoration', t => {
  const h = runtime(t), source = helpers.documentNoteReferenceRecords(h.model).find(entry => entry.note.id === 'moving')
  h.select({ anchor: source.point, focus: source.point }, source.host)
  const handle = h.studio.events.addEvent('CommandExecuted', event => {
    if (event.id !== 'doc.command.move-footnote') return
    h.studio.documentInput.select(h.model.id, helpers.documentInputLocation(at('other', 2)), h.studio.getDocumentRevision(h.model.id))
  })
  t.onTestFinished(() => handle.dispose())
  const result = h.move()
  assert.equal(result.changed, true); assert.equal(result.selectionCurrent, false)
  assert.equal(h.input().location.selection.anchor.blockId, 'other')
  assert.equal(h.input().location.selection.anchor.offset, 2)
})
