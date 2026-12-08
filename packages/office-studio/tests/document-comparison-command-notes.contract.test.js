import assert from 'node:assert/strict'
import { test } from 'vitest'
import * as product from '../src/index.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { cloneModel } from '../src/domain/serialization.ts'

// Exercises real Facade/command/history with an instance parser port.

function fixture(id, text, noteText) {
  const model = product.createBlankDocument(); model.id = id
  const block = createParagraph(''); block.id = `${id}-body`
  const run = { ...createRun('1'), metadata: { note: { type: 'footnote', noteId: `${id}-note` } } }
  block.runs = [createRun(text), run, createRun(' tail')]; model.blocks = [block]
  model.footnotes = { [`${id}-note`]: { id: `${id}-note`, text: noteText, referenceBlockId: block.id, referenceRunId: run.id } }
  return model
}
const visible = model => [runText(model.blocks[0].runs), Object.values(model.footnotes).map(note => note.text)]

test('one comparison command publishes body and paired note revisions as one undoable history and reopens through the public snapshot', async () => {
  const original = fixture('target', 'Old ', 'Old note'), incoming = fixture('incoming', 'New ', 'New note')
  let released = 0, requests = 0
  const studio = new product.OfficeStudio({ document: original, currentUserId: 'reviewer', parserFactory: () => ({
    async parse(file, options) {
      requests++; assert.equal(options.unitId, original.id); assert.equal(options.signal.aborted, false)
      const model = cloneModel(incoming); model.id = options.unitId
      return { kind: 'document', format: 'docx', model, fileName: file.name, size: file.size,
        parserVersion: 'note-comparison-draft', diagnostics: [], stats: {}, capabilities: [] }
    }, dispose() { released++ },
  }) })
  studio.activateDocument(original.id)
  const document = new product.FDocument(studio, original.id); let reopened
  try {
    const before = cloneModel(document.getModel())
    const result = await document.compareDocument(new File(['draft'], 'incoming.docx'), { reviewer: 'Mira' })
    assert.equal(result.changed, true); assert.equal(requests, 1); assert.equal(released, 1)
    assert.deepEqual(visible(document.getModel()), visible(incoming))
    assert.deepEqual(Object.keys(document.getModel().footnotes), ['target-note'])
    const edited = cloneModel(document.getModel())
    assert.equal(document.undo(), true); assert.deepEqual(visible(document.getModel()), visible(before))
    assert.equal(document.undo(), false, 'body and all paired notes belong to one content history')
    assert.equal(document.redo(), true); assert.deepEqual(visible(document.getModel()), visible(edited))
    reopened = new product.OfficeStudio({ document: JSON.parse(JSON.stringify(document.save())), currentUserId: 'reviewer' })
    const saved = new product.FDocument(reopened, original.id)
    saved.resolveRevisions('reject', { all: true })
    assert.deepEqual(visible(saved.getModel()), visible(before))
    assert.deepEqual(Object.keys(saved.getModel().footnotes), ['target-note'])
  } finally { reopened?.dispose(); studio.dispose() }
})
