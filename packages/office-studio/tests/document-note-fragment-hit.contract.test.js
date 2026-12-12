import { test } from 'vitest'
import assert from 'node:assert/strict'
import { hitTestDocumentNoteRegion } from '../src/features/document/layout/document-note-hit.ts'
import { documentFlowContentFragments } from '../src/features/document/layout/document-note-layout-common.ts'
import { documentLayoutForBlockHost } from '../src/features/document/layout/document-auxiliary-layout.ts'

function notes() {
  const host = { kind: 'note', noteKind: 'endnote', noteId: 'a' }
  const column = (index, y) => ({ index, x: 10 + 100 * index, y, width: 90, height: 100 })
  const page = { index: 0, x: 0, y: 0, width: 210, height: 220, content: { x: 10, y: 10, width: 190, height: 200 },
    sections: [{ fragment: 2, columns: [column(0, 10), column(1, 10)] }, { fragment: 3, columns: [column(0, 110)] }] }
  const right = { page: 0, x: 110, y: 30, width: 60, height: 18, column: 1, sectionFragment: 2 }
  const next = { ...right, x: 10, y: 130, column: 0, sectionFragment: 3 }
  const line = { ...right, target: { blockId: 'text' }, start: 0, end: 0, baseline: 42, glyphs: [] }
  const result = { lines: [line], dividers: [], cells: [], images: [{ ...next, blockId: 'photo' }],
    sourceBreaks: [{ ...right, blockId: 'break' }], structureFragments: [{ ...next, blockId: 'container' }] }
  const auxiliaryContent = documentFlowContentFragments(result, { pages: [page] }, host, 'body')
  return { host, layout: { auxiliaryContent, pages: [page], lines: [], cells: [], pageContent: [],
    sourceBreaks: [{ blockId: 'body-break' }], structureFragments: [{ blockId: 'body-container' }] } }
}

test('same-page note fragments follow the section before the column and cannot borrow another caret', () => {
  const { layout, host } = notes()
  assert.deepEqual(layout.auxiliaryContent.map(item => [item.columns[0].index, item.continuedBefore, item.continuedAfter]),
    [[1, false, true], [0, true, false]])
  assert.equal(hitTestDocumentNoteRegion(layout, 120, 33).point.blockId, 'text')
  const photo = hitTestDocumentNoteRegion(layout, 20, 133)
  assert.deepEqual(photo.host, host)
  assert.equal(photo.point, undefined)
  assert.equal(hitTestDocumentNoteRegion(layout, 105, 33), undefined)
  const scoped = documentLayoutForBlockHost(layout, host)
  assert.deepEqual(scoped.sourceBreaks.map(item => item.blockId), ['break'])
  assert.deepEqual(scoped.structureFragments.map(item => item.blockId), ['container'])
  layout.pages[0].isParityBlank = true
  assert.equal(hitTestDocumentNoteRegion(layout, 120, 33), undefined)
})

test('one note layout with multiple columns accepts the pointed column and excludes the gutter', () => {
  const { layout } = notes(), [content] = layout.auxiliaryContent
  Object.assign(content, { x: 10, width: 190, columns: layout.pages[0].sections[0].columns })
  assert.equal(hitTestDocumentNoteRegion(layout, 120, 33).point.blockId, 'text')
  assert.equal(hitTestDocumentNoteRegion(layout, 20, 33).point, undefined)
  assert.equal(hitTestDocumentNoteRegion(layout, 105, 33), undefined)
})
