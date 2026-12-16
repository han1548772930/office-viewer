import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentRectScrollOffset, documentVisiblePageIndices, documentViewportLocation, zoomedDocumentScrollOffset } from '../src/features/document/layout/document-viewport.ts'

const layout = {
  width: 850, height: 2350,
  pages: [{ index: 0, y: 28, height: 1123 }, { index: 1, y: 1175, height: 1123 }],
  lines: [
    { y: 100, height: 22, target: { blockId: 'heading-1' } },
    { y: 122, height: 22, target: { blockId: 'paragraph-1' } },
    { y: 1250, height: 22, target: { blockId: 'heading-2' } },
  ],
}
const viewport = { width: 1000, height: 600, scrollLeft: 0, scrollTop: 0, zoom: 100 }

test('outline viewport bounds use logical coordinates, zoom and horizontal page centering', () => {
  const original = structuredClone(layout)
  assert.deepEqual(documentViewportLocation(layout, viewport), {
    pageIndex: 0, firstVisibleBlockId: 'heading-1', top: 0, bottom: 600, left: -75, right: 925,
  })
  const location = documentViewportLocation(layout, { ...viewport, width: 500, scrollLeft: 20, scrollTop: 2450, zoom: 200 })
  assert.deepEqual(location, { pageIndex: 1, firstVisibleBlockId: 'heading-2', top: 1225, bottom: 1525, left: 10, right: 260 })
  assert.deepEqual(layout, original)
})

test('a hidden viewport reports no visible paragraph or active page', () => {
  const location = documentViewportLocation(layout, { ...viewport, height: 0 })
  assert.equal(location.pageIndex, undefined)
  assert.equal(location.firstVisibleBlockId, undefined)
})

test('the physical page at viewport center uses the preceding end edge and the next page across a gap', () => {
  const firstEnd = layout.pages[0].y + layout.pages[0].height
  assert.equal(documentViewportLocation(layout, { ...viewport, scrollTop: firstEnd - 1, height: 2 }).pageIndex, 0)
  assert.equal(documentViewportLocation(layout, { ...viewport, scrollTop: firstEnd, height: 2 }).pageIndex, 1)
  assert.equal(documentViewportLocation(layout, { ...viewport, scrollTop: 1160, height: 2 }).pageIndex, 1)
})

test('a viewport center past the final materialized page stays unknown instead of clamping to the last page', () => {
  const lastEnd = layout.pages.at(-1).y + layout.pages.at(-1).height
  assert.equal(documentViewportLocation(layout, { ...viewport, scrollTop: lastEnd - 1, height: 2 }).pageIndex, 1)
  assert.equal(documentViewportLocation(layout, { ...viewport, scrollTop: lastEnd, height: 2 }).pageIndex, undefined)
  const partial = { ...layout, pages: layout.pages.slice(0, 1) }
  assert.equal(documentViewportLocation(partial, { ...viewport, scrollTop: 1050, height: 600 }).pageIndex, undefined)
  assert.equal(documentViewportLocation(partial, { ...viewport, scrollTop: 1050, height: 100 }).pageIndex, 0)
})

test('physical parity blanks retain their page number even when they have no visible text', () => {
  const blank = { ...layout, pages: layout.pages.map(page => ({ ...page, isParityBlank: page.index === 1 })), lines: [] }
  const location = documentViewportLocation(blank, { ...viewport, scrollTop: 1200 })
  assert.equal(location.pageIndex, 1)
  assert.equal(location.firstVisibleBlockId, undefined)
})

test('a visible table paragraph reports its root and real paragraph IDs without changing root-line DTOs', () => {
  const nested = { ...layout, lines: [
    { y: 100, height: 22, target: { blockId: 'table', row: 0, col: 1, cellBlockId: 'cell-heading' } },
    { y: 122, height: 22, target: { blockId: 'next-heading' } },
  ] }
  assert.deepEqual(documentViewportLocation(nested, viewport), {
    pageIndex: 0, firstVisibleBlockId: 'table', firstVisibleParagraphId: 'cell-heading', top: 0, bottom: 600, left: -75, right: 925,
  })
  const root = documentViewportLocation(nested, { ...viewport, scrollTop: 122 })
  assert.equal(root.firstVisibleBlockId, 'next-heading')
  assert.equal(Object.hasOwn(root, 'firstVisibleParagraphId'), false)
  assert.equal(documentViewportLocation(nested, { ...viewport, height: 0 }).firstVisibleParagraphId, undefined)
})

test('visible line bounds are strict at page edges and do not confuse paragraph start with visibility', () => {
  assert.equal(documentViewportLocation(layout, { ...viewport, scrollTop: 110, height: 20 }).firstVisibleBlockId, 'heading-1')
  assert.equal(documentViewportLocation(layout, { ...viewport, scrollTop: 122, height: 20 }).firstVisibleBlockId, 'paragraph-1')
  assert.equal(documentViewportLocation(layout, { ...viewport, scrollTop: 1160, height: 10 }).firstVisibleBlockId, undefined)
})

test('prepared viewport lookup reads only visible page buckets without scanning or copying full-document lines', () => {
  const pages = Array.from({ length: 200 }, (_, index) => ({ index, y: index * 1200 + 28, height: 1123 }))
  const reads = []
  const pageContent = Array.from({ length: pages.length }, (_, index) => ({
    get lines() {
      reads.push(index)
      assert.ok(index === 180 || index === 181, 'only pages intersecting the viewport may be read')
      return index === 180 ? [] : [
        { y: pages[index].y + 10, height: 22, target: { blockId: 'table', cellBlockId: 'nested-heading' } },
        { y: pages[index].y + 10, height: 22, target: { blockId: 'second-column' } },
      ]
    },
  }))
  const indexed = { width: 850, height: 240000, pages, pageContent,
    get lines() { throw new Error('prepared scroll must not visit the full line list') },
  }
  const location = documentViewportLocation(indexed, { ...viewport, scrollTop: pages[180].y + 1000, height: 600 })
  assert.equal(location.firstVisibleBlockId, 'table')
  assert.equal(location.firstVisibleParagraphId, 'nested-heading')
  assert.deepEqual(reads, [180, 181])
})

test('page-indexed viewport keeps strict edges and paragraph order within multicolumn pages', () => {
  const lines = [
    { y: 122, height: 22, target: { blockId: 'first-column' } },
    { y: 100, height: 22, target: { blockId: 'second-column' } },
  ]
  const indexed = { ...layout, lines, pageContent: [{ lines }, { lines: [] }] }
  assert.equal(documentViewportLocation(indexed, { ...viewport, scrollTop: 110, height: 30 }).firstVisibleBlockId, 'first-column')
  assert.equal(documentViewportLocation(indexed, { ...viewport, scrollTop: 100, height: 22 }).firstVisibleBlockId, 'second-column')
  assert.equal(documentViewportLocation(indexed, { ...viewport, scrollTop: 144, height: 20 }).firstVisibleBlockId, undefined)
  assert.equal(documentViewportLocation(indexed, { ...viewport, height: 0 }).firstVisibleBlockId, undefined)
})

test('zoom preserves the reading position rather than jumping to an off-screen text selection', () => {
  const offset = zoomedDocumentScrollOffset(layout, { ...viewport, width: 500, scrollLeft: 100, scrollTop: 900 }, 150)
  assert.deepEqual(offset, { left: 275, top: 1500 })
  const restored = zoomedDocumentScrollOffset(layout, { ...viewport, width: 500, scrollLeft: offset.left, scrollTop: offset.top, zoom: 150 }, 100)
  assert.deepEqual(restored, { left: 100, top: 900 })
})

test('zoom respects centered narrow documents, explicit anchors and scroll limits', () => {
  assert.deepEqual(zoomedDocumentScrollOffset(layout, viewport, 50), { left: 0, top: 0 })
  assert.deepEqual(zoomedDocumentScrollOffset(layout, { ...viewport, width: 500, scrollLeft: 100, scrollTop: 900 }, 200, { x: 20, y: 40 }), { left: 220, top: 1840 })
})

test('zoom centers the same physical point when the outline moves out of the dock', () => {
  const pages = { ...layout, width: 1640 }
  const before = { ...viewport, width: 766, scrollLeft: 544 }
  const offset = zoomedDocumentScrollOffset(pages, before, 150, undefined, 1022)
  assert.equal((offset.left + 511) / 1.5, 544 + 383)
  assert.equal(zoomedDocumentScrollOffset(pages, before, 150, { x: 40, y: 0 }, 1022).left, (544 + 40) * 1.5 - 40)
})

test('caret visibility scrolls only the minimum distance and retains a visible caret', () => {
  assert.deepEqual(documentRectScrollOffset(layout, viewport, { x: 100, y: 100, width: 1, height: 20 }), { left: 0, top: 0 })
  assert.deepEqual(documentRectScrollOffset(layout, { ...viewport, width: 500 }, { x: 650, y: 900, width: 1, height: 20 }), { left: 179, top: 348 })
  assert.deepEqual(documentRectScrollOffset(layout, { ...viewport, scrollTop: 1700 }, { x: 100, y: 1500, width: 1, height: 20 }), { left: 0, top: 1472 })
})

test('oversized targets and document edges stay within the scrollable content', () => {
  const offset = documentRectScrollOffset(layout, viewport, { x: 0, y: 2300, width: 850, height: 400 })
  assert.deepEqual(offset, { left: 0, top: 1750 })
})

test('raster page visibility intersects both axes in horizontal flow and keeps CSS overscan at zoom', () => {
  const pages = [0, 1, 2].map(index => ({ index, x: 20 + index * 540, y: 20, width: 520, height: 640 }))
  const horizontal = { width: 1640, height: 680, pages, lines: [], pageLayoutType: 'horizontal' }
  const view = { width: 400, height: 200, zoom: 100, scrollLeft: 600, scrollTop: 0 }
  assert.deepEqual([...documentVisiblePageIndices(horizontal, view, 0)], [1])
  assert.deepEqual([...documentVisiblePageIndices(horizontal, view)], [0, 1])
  assert.deepEqual([...documentVisiblePageIndices(horizontal, { ...view, zoom: 200, scrollLeft: 1200 })], [1])
  assert.deepEqual([...documentVisiblePageIndices(horizontal, { ...view, scrollTop: 1000 })], [])
  assert.deepEqual([...documentVisiblePageIndices(horizontal, { ...view, zoom: 0 })], [])
  assert.deepEqual([...documentVisiblePageIndices(horizontal, { ...view, width: 0 })], [])
})

test('fit start and centered mixed-width pages use their actual horizontal origin for raster visibility', () => {
  const page = { index: 0, x: 20, y: 20, width: 520, height: 640 }, single = { width: 560, height: 680, pages: [page], lines: [] }
  const view = { width: 800, height: 200, zoom: 100, scrollLeft: 0, scrollTop: 0 }
  assert.deepEqual([...documentVisiblePageIndices(single, view, 0)], [0])
  assert.deepEqual([...documentVisiblePageIndices(single, { ...view, pageAlign: 'start', pagePaddingX: 850 }, 0)], [])
  const vertical = { width: 840, height: 1360, pages: [
    { ...page, width: 100 }, { ...page, index: 1, width: 800, y: 700 },
  ], lines: [] }
  assert.deepEqual([...documentVisiblePageIndices(vertical, { ...view, width: 200, height: 1000, scrollLeft: 300 }, 0)], [1])
})

test('visible raster page lookup skips preceding physical pages without visiting all prepared buckets', () => {
  const reads = [], pages = Array.from({ length: 200 }, (_, index) => ({ index, x: index * 220 + 20, y: 20, width: 200, height: 200 }))
  const tracked = new Proxy(pages, { get(target, key, receiver) {
    if (typeof key === 'string' && /^\d+$/u.test(key)) reads.push(Number(key))
    return Reflect.get(target, key, receiver)
  } })
  const horizontal = { width: 44020, height: 240, pages: tracked, lines: [], pageLayoutType: 'horizontal' }
  assert.deepEqual([...documentVisiblePageIndices(horizontal, { width: 180, height: 200, zoom: 100, scrollLeft: 180 * 220 + 20, scrollTop: 0 }, 0)], [180])
  assert.ok(reads.length < 20)
  assert.ok(!reads.includes(20), 'no sequential scan over earlier pages')
})
