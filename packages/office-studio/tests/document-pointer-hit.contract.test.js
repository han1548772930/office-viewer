import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createRun } from '../src/features/document/model/document-model.ts'
import { emptyLayout, hitTestDocument } from '../src/features/document/layout/document-layout.ts'

// Published geometry contracts for pointer routing; execution is deferred.
const rect = (x, y, width, height) => ({ x, y, width, height })
function line(id, x, y, extra = {}) {
  return { ...rect(x, y, 20, 20), target: { blockId: id }, start: 0, end: 1, baseline: y + 15,
    page: 0, sectionFragment: 0, column: 0, glyphs: [{ ...rect(x, y, 20, 20), text: 'A', offset: 0,
      end: 1, run: createRun('A'), font: '12px Arial' }], ...extra }
}
function cell(id, depth, area, extra = {}) {
  return { ...area, cellId: id, tableId: id + '-table', target: { blockId: id + '-table', row: 0, col: 0 },
    depth, fill: 'transparent', page: 0, sectionFragment: 0, column: 0, ...extra }
}
function geometry(lines, cells = [], columns = []) {
  const area = rect(0, 0, 300, 300)
  return { ...emptyLayout(), lines: Object.freeze(lines), cells: Object.freeze(cells),
    pages: [{ ...area, content: area, index: 0, sectionId: 'first', pageNumber: 1, pageNumberStart: 1,
      sectionPageIndex: 0, orientation: 'portrait', isParityBlank: false,
      sections: [{ ...area, fragment: 0, sectionId: 'first', columns, usedHeight: 0,
        hasExplicitColumnBreak: false, columnSeparator: 'none' }] }],
    pageContent: [{ lines: Object.freeze(lines), cells: Object.freeze(cells), images: [], dividers: [], columnSeparators: [] }] }
}

test('a deeper nested cell takes priority over a smaller containing outer cell and nearer body text', () => {
  const nested = cell('nested', 1, rect(0, 0, 100, 100)), outer = cell('outer', 0, rect(30, 30, 40, 40))
  const lines = [line('body', 40, 40), line('outer-text', 40, 40, { tableCellId: 'outer' }),
    line('nested-text', 10, 70, { tableCellId: 'nested' })]
  const layout = geometry(lines, [outer, nested]), before = structuredClone(layout)
  assert.equal(hitTestDocument(layout, 45, 45).blockId, 'nested-text')
  assert.deepEqual(layout, before)
  for (const wrongFrame of [{ column: 1 }, { sectionFragment: 1 }]) {
    const foreign = line('foreign', 40, 40, { tableCellId: 'nested', ...wrongFrame })
    assert.equal(hitTestDocument(geometry([foreign, ...lines], [outer, nested]), 45, 45).blockId, 'nested-text')
  }
})

test('same-depth overlapping cells use smaller authored area and then stable layout order', () => {
  const small = cell('small', 1, rect(30, 30, 40, 40)), equal = cell('equal', 1, rect(30, 30, 40, 40))
  const big = cell('big', 1, rect(0, 0, 100, 100))
  const lines = [line('big-text', 40, 40, { tableCellId: 'big' }),
    line('equal-text', 40, 40, { tableCellId: 'equal' }), line('small-text', 40, 40, { tableCellId: 'small' })]
  assert.equal(hitTestDocument(geometry(lines, [big, small, equal]), 45, 45).blockId, 'small-text')
  assert.equal(hitTestDocument(geometry(lines, [equal, small, big]), 45, 45).blockId, 'equal-text')
})

test('a clipped or empty selected cell never redirects its click to text in another cell or the body', () => {
  const nested = cell('nested', 1, rect(0, 0, 100, 100))
  const clipped = line('hidden-text', 40, 40, { tableCellId: 'nested', clip: rect(40, 40, 0, 20) })
  assert.equal(hitTestDocument(geometry([line('body', 40, 40), clipped], [nested]), 45, 45), undefined)
  assert.equal(hitTestDocument(geometry([line('body', 40, 40)], [nested]), 45, 45), undefined)
})

test('a matching column beats a geometrically closer line from a different column in either source order', () => {
  const columns = [rect(0, 0, 100, 300), rect(150, 0, 100, 300)]
  const selected = line('left-column', 20, 220), nearby = line('right-column', 150, 10, { column: 1 })
  for (const lines of [[nearby, selected], [selected, nearby]]) {
    assert.equal(hitTestDocument(geometry(lines, [], columns), 80, 10).blockId, 'left-column')
  }
})

test('auxiliary story columns take their bounds from their own host and physical column', () => {
  const host = { kind: 'note', noteKind: 'footnote', noteId: 'footnote-1' }
  const note = line('note-text', 20, 220, { host, column: 1 }), body = line('body-text', 150, 10)
  const layout = geometry([body, note], [], [rect(150, 0, 100, 300)])
  layout.auxiliaryContent = [{ ...rect(0, 0, 250, 280), host, page: 0, lines: [note],
    columns: [{ ...rect(150, 0, 100, 280), index: 0 }, { ...rect(0, 0, 100, 280), index: 1 }] }]
  assert.equal(hitTestDocument(layout, 80, 10).blockId, 'note-text')
})

test('gutter dragging preserves weighted distance, equal-score order and the page of the chosen line', () => {
  const first = line('previous-page', 70, 260), next = line('next-page', 70, 340, { page: 1 })
  const layout = geometry([first, next])
  const secondPage = { ...layout.pages[0], y: 330, index: 1, content: rect(0, 330, 300, 300) }
  layout.pages.push(secondPage)
  layout.pageContent.push({ ...layout.pageContent[0], lines: [next], cells: [] })
  // At y=310 the two visible line edges are each 30 px away.
  assert.equal(hitTestDocument(layout, 80, 310).blockId, 'previous-page')
  assert.equal(hitTestDocument(layout, 80, 312).blockId, 'next-page')
  assert.equal(hitTestDocument(layout, 80, 312).pageAffinity, 1)
  const weighted = geometry([line('near-x', 80, 31), line('near-y', 130, 0)])
  assert.equal(hitTestDocument(weighted, 80, 20).blockId, 'near-y')
})

test('in-page pointers inspect the page bucket, retain clip clamping, and do not select a parity blank', () => {
  const text = line('clipped-text', 40, 40, { clip: rect(40, 40, 5, 20) }), layout = geometry([text])
  Object.defineProperties(layout, {
    lines: { get() { throw new Error('A page hit must not inspect the full document line array') } },
    cells: { get() { throw new Error('A page hit must not inspect the full document cell array') } },
  })
  assert.equal(hitTestDocument(layout, 100, 45).offset, 0)
  layout.pages[0].isParityBlank = true
  assert.equal(hitTestDocument(layout, 100, 45), undefined)
})
