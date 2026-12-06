import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createRun } from '../src/features/document/model/document-model.ts'
import { wrapRuns } from '../src/features/document/layout/document-text-layout.ts'

const measurer = { measure: text => [...text].length }
const label = (markerId, offset, noteReferenceCount = 0) => ({ markerId, offset, noteReferenceCount, noteKind: 'footnote', noteId: 'n', label: '*' })
const markerGlyphs = lines => lines.flatMap(line => line.glyphs).filter(glyph => glyph.note?.role === 'bodyLabel')

test('positioned symbols paint at each authored paragraph boundary without adding source characters', () => {
  const runs = [createRun('ABCD')], bodyLabels = [label('middle', 1), label('again', 1), label('end', 4)]
  const lines = wrapRuns(runs, 100, measurer, true, undefined, undefined, { bodyLabels })
  assert.deepEqual(markerGlyphs(lines).map(glyph => [glyph.note.markerId, glyph.offset, glyph.end]), [['middle', 1, 1], ['again', 1, 1], ['end', 4, 4]])
  assert.equal(lines[0].glyphs.map(glyph => glyph.text).join(''), 'A**BCD*')
  assert.equal(lines[0].end, 4)
  assert.equal(runs[0].text, 'ABCD')
})

test('same-offset symbols remain on the correct side of empty note references', () => {
  const reference = { ...createRun(''), id: 'empty', metadata: { note: { type: 'endnote', noteId: 'child' } } }
  const runs = [createRun('A'), reference, createRun('B')]
  const display = { references: new Map([['empty', { noteKind: 'endnote', noteId: 'child', label: '' }]]),
    bodyLabels: [label('before', 1, 0), label('after', 1, 1)] }
  const lines = wrapRuns(runs, 100, measurer, true, undefined, undefined, display)
  assert.deepEqual(lines[0].glyphs.filter(glyph => glyph.note).map(glyph => glyph.note.markerId ?? glyph.note.noteId), ['before', 'child', 'after'])
})

test('wrapping keeps an interior symbol with the following character so a continuation emits it once', () => {
  const runs = [createRun('ABCD')], bodyLabels = [label('middle', 1)]
  const lines = wrapRuns(runs, 2, measurer, true, undefined, undefined, { bodyLabels })
  assert.equal(markerGlyphs(lines).length, 1)
  assert.ok(!lines[0].glyphs.some(glyph => glyph.note?.markerId))
  const continuation = wrapRuns([{ ...runs[0], text: 'BCD' }], 2, measurer, true, undefined, undefined, { bodyLabels }, { paragraphRuns: runs, sourceOffset: 1 })
  assert.equal(markerGlyphs(continuation).length, 1)
  const later = wrapRuns([{ ...runs[0], text: 'CD' }], 2, measurer, true, undefined, undefined, { bodyLabels }, { paragraphRuns: runs, sourceOffset: 2 })
  assert.equal(markerGlyphs(later).length, 0)
})

test('symbol markup uses derived underline/strike and does not change author runs', () => {
  const runs = [createRun('A')]
  const lines = wrapRuns(runs, 100, measurer, true, undefined, undefined, {
    bodyLabels: [{ ...label('new', 0), revision: 'insertion' }, { ...label('old', 1), revision: 'deletion' }],
  })
  assert.deepEqual(markerGlyphs(lines).map(glyph => [glyph.run.underline, glyph.run.strike]), [[true, false], [false, true]])
  assert.equal(runs[0].underline, false); assert.equal(runs[0].strike, false)
})
