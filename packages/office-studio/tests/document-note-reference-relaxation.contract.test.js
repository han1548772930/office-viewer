import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { DocumentNoteReferenceRelaxation } from '../src/features/document/layout/document-note-reference-relaxation.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'

// Unrun contracts. Full source fidelity and physical Office pagination remain
// subject to the unified browser/file acceptance phase.
function fixture() {
  const model = createBlankDocument(); model.id = 'note-reference-relaxation'
  model.blocks = ['a', 'b', 'c'].map(id => ({ ...createParagraph(id), id }))
  for (const block of [...model.blocks]) {
    const point = { blockId: block.id, offset: 1 }
    insertDocumentNote(model, { anchor: point, focus: point }, 'footnote', { noteId: block.id, text: 'Note ' + block.id })
  }
  const pages = new Map([['footnote:a', 1], ['footnote:b', 2], ['footnote:c', 3]])
  const labels = resolveDocumentNoteLabels(model, pages)
  const floors = new Map([...labels].map(([key, label]) => [label.reference.run.id, pages.get(key)]))
  return { model, labels, pages, floors, runs: [...labels.values()].map(label => label.reference.run.id),
    relax: new DocumentNoteReferenceRelaxation() }
}

test('stable source-order improvements are accepted and permit retesting earlier rejected roots', () => {
  const value = fixture(), checkpoint = { owner: 'stable' }
  assert.deepEqual(value.relax.begin(value.labels, value.pages, value.floors, 5, checkpoint), value.runs)
  assert.equal(value.relax.settle(value.pages, 5), checkpoint)
  assert.deepEqual(value.relax.begin(value.labels, value.pages, value.floors, 5, checkpoint), [value.runs[2]])
  assert.equal(value.relax.settle(value.pages, 5), checkpoint)
  assert.deepEqual(value.relax.begin(value.labels, value.pages, value.floors, 5, checkpoint), [value.runs[1]])
  const earlier = new Map(value.pages); earlier.set('footnote:b', 1); earlier.set('footnote:c', 4)
  assert.equal(value.relax.settle(earlier, 6), undefined)
  assert.equal(value.relax.pending, false)
  assert.deepEqual(value.relax.begin(value.labels, earlier, value.floors, 6, checkpoint), value.runs)
})

test('a later first reference or a missing root restores the complete checkpoint even when total pages decrease', () => {
  for (const missing of [false, true]) {
    const value = fixture(), checkpoint = { geometry: { sections: ['retained'], source: value.model } }
    value.relax.begin(value.labels, value.pages, value.floors, 7, checkpoint)
    const candidate = new Map(value.pages)
    if (missing) candidate.delete('footnote:a')
    else candidate.set('footnote:a', 2)
    assert.equal(value.relax.settle(candidate, 4), checkpoint)
    assert.equal(value.relax.pending, false)
  }
})

test('a failed joint candidate advances to individual roots without retrying forever', () => {
  const value = fixture(), checkpoint = () => {}, candidates = []
  for (;;) {
    const release = value.relax.begin(value.labels, value.pages, value.floors, 5, checkpoint)
    if (!release) break
    candidates.push(release)
    assert.equal(value.relax.reject(), checkpoint)
    assert.ok(candidates.length <= 4)
  }
  assert.deepEqual(candidates, [value.runs, [value.runs[2]], [value.runs[1]], [value.runs[0]]])
  assert.equal(value.relax.hasCandidate(value.labels, value.pages, value.floors), false)
  assert.equal(value.relax.reject(), undefined)
})

test('an active trial retains independent reference coordinates and cannot be replaced by another trial', () => {
  const value = fixture(), checkpoint = { name: 'base' }
  value.relax.begin(value.labels, value.pages, value.floors, 5, checkpoint)
  assert.throws(() => value.relax.begin(value.labels, value.pages, value.floors, 5, {}), /候选/)
  value.pages.set('footnote:c', 2)
  assert.equal(value.relax.settle(value.pages, 5), undefined, 'mutating the caller map must not mutate the baseline')
})

test('the same source pages can improve by shortening a note continuation, while zero-floor roots need no trial', () => {
  const value = fixture(), checkpoint = {}
  value.relax.begin(value.labels, value.pages, value.floors, 8, checkpoint)
  assert.equal(value.relax.settle(value.pages, 7), undefined)
  value.floors.clear()
  assert.equal(value.relax.hasCandidate(value.labels, value.pages, value.floors), false)
  assert.equal(value.relax.begin(value.labels, value.pages, value.floors, 7, checkpoint), undefined)
})

test('an unchanged opening joint pass proves individual floors inactive, while a returning cycle does not', () => {
  for (const sameOpening of [true, false]) {
    const value = fixture(), checkpoint = {}
    value.relax.begin(value.labels, value.pages, value.floors, 5, checkpoint)
    value.relax.observePass(sameOpening)
    value.relax.observePass(true)
    assert.equal(value.relax.settle(value.pages, 5), checkpoint)
    assert.equal(value.relax.hasCandidate(value.labels, value.pages, value.floors), !sameOpening)
  }
})

test('full note pagination retains every source paragraph and stable geometry after reference-floor relaxation', () => {
  const value = fixture(), model = value.model
  model.page = { width: 240, height: 230, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 }
  const paragraph = (id, text) => {
    const block = { ...createParagraph(text), id }
    Object.assign(block.style, { lineHeight: 20, spacingRule: 'exact', spaceBefore: 0, spaceAfter: 0,
      keepLines: false, keepNext: false, widowControl: true, wordWrap: true })
    return block
  }
  const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
  model.blocks[0].runs[0].text = 'A'.repeat(90)
  model.blocks[1].runs[0].text = 'B'.repeat(75)
  for (const [id, note] of Object.entries(model.footnotes)) {
    note.content = story(Array.from({ length: id === 'b' ? 8 : 3 }, (_, index) => paragraph(id + '-note-' + index, 'Text ' + index)))
  }
  setDocumentNoteSettings(model, 'footnote', { separator: story([paragraph('separator', 'S')]),
    continuationSeparator: story([paragraph('continuation', 'C'.repeat(18))]), continuationNotice: story([paragraph('notice', 'N')]) })
  const before = structuredClone(model), measurer = { measure: text => [...text].length * 6 }
  const first = layoutDocument(model, measurer), second = layoutDocument(model, measurer)
  const coordinates = result => result.auxiliaryContent.filter(fragment => fragment.host.kind === 'note')
    .map(fragment => [fragment.host.noteId, fragment.page, fragment.x, fragment.y, fragment.height,
      fragment.lines.map(line => [line.target.blockId, line.start, line.end])])
  assert.deepEqual(coordinates(first), coordinates(second))
  for (const [id, note] of Object.entries(model.footnotes)) {
    const fragments = first.auxiliaryContent.filter(fragment => fragment.host.kind === 'note' && fragment.host.noteId === id)
    const lines = fragments.flatMap(fragment => fragment.lines).filter(line => !line.repeatedHeader)
    assert.deepEqual(lines.map(line => line.target.blockId), note.content.blocks.map(block => block.id))
  }
  assert.equal((first.diagnostics ?? []).some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED'), false)
  assert.deepEqual(model, before)
})
