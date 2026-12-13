import { projectDocumentPagePresentation } from '../src/features/document/layout/document-page-presentation.ts'
import { appendDocumentGroupImages } from '../src/features/document/layout/document-drawing-group-layout.ts'
import { projectDocumentTableViewports } from '../src/features/document/layout/document-table-viewport.ts'
import { assertDocumentPrintPlacements, captureDocumentPrintDialogInstances, matchesDocumentPrintDrawingInstance as matchesPrint } from '../src/features/document/printing/document-print-drawings.ts'
import { documentShapeProjectionForInstance } from '../src/features/document/controllers/document-shape-canvas.ts'
import { documentDrawingInstanceKey, documentDrawingReflowKey } from '../src/features/document/layout/document-drawing-group-layout.ts'
import { projectDocumentPrintSelection } from '../src/features/document/printing/document-print-selection.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentLayoutShapes } from '../src/features/document/layout/document-shape-layout.ts'
import { documentLayoutCharts } from '../src/features/document/layout/document-chart-layout.ts'
import { captureDocumentDrawingInstances, documentDrawingCanvasObjects, documentDrawingAtPoint, documentDrawingSelectionInstances, documentDrawingSelectedObjects } from '../src/features/document/controllers/document-drawing-canvas.ts'
import { documentChartHoverPlacement } from '../src/features/document/charts/document-chart-hover.ts'
import { createBlankDocument } from '../src/domain/model.ts'

function repeated() {
  const geometry = { width: 20, height: 12, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }
  const placement = { wrappingStyle: 'inline', anchor: { paragraphId: 'p', runId: 'r' } }
  const group = { id: 'g', primaryId: 's', primaryRef: { kind: 'shape', id: 's' }, frame: geometry, placement,
    images: [], shapes: [{ id: 's', source: { kind: 'preset', preset: 'rect' }, geometry, placement }], charts: [{ id: 'c', geometry, placement }, { id: 'hidden', geometry, placement, visible: false }] }
  const shapeAtom = { shapeId: 's', shape: group.shapes[0], group, box: { width: 20 } }
  const lines = [0, 1].map(column => ({ page: 1, column, tableCellId: 'cell', repeatedHeader: true,
    clip: { x: column * 100, y: 0, width: 10, height: 12 }, glyphs: [{ offset: 0, x: column * 100, y: 0, shapeAtom }] }))
  return { lines, images: [] }
}

test('a repeated group uses the clicked column for bounds, chart hover and nested member geometry', () => {
  const layout = repeated(), charts = documentLayoutCharts(layout), shapes = documentLayoutShapes(layout)
  assert.equal(charts.length, 2)
  assert.notEqual(charts[0].key, charts[1].key); assert.notEqual(shapes[0].key, shapes[1].key)
  assert.deepEqual(documentLayoutShapes(layout, [layout.lines[1]]).map(shape => shape.x), [100])
  const model = createBlankDocument(), objects = documentDrawingCanvasObjects(model, layout)
  assert.equal(objects.some(object => object.inkPath), false, 'preset members use their affine outline')
  const hit = documentDrawingAtPoint(objects, 105, 3)
  assert.equal(hit.ref.kind, 'group'); assert.equal(documentDrawingAtPoint(objects, 115, 3), undefined)
  const ordered = documentDrawingSelectionInstances(objects, new Map([['group:g', hit]]))
  assert.equal(documentDrawingSelectedObjects(ordered, [hit.ref])[0], hit)
  assert.equal(ordered.find(item => item.ref.kind === 'chart').x, 100)
  assert.equal(objects.find(item => item.ref.kind === 'chart').x, 0)
  const chart = ordered.find(item => item.ref.kind === 'chart')
  assert.equal(documentChartHoverPlacement(model, objects, charts, chart, { x: 105, y: 3 }).placement, charts[1])
  assert.equal(documentChartHoverPlacement(model, objects, charts, { ...chart, key: undefined }, { x: 105, y: 3 }), undefined)
})

test('printing uses physical bitmap ownership while accepting group members on another source line', () => {
  const layout = repeated(), [left, right] = layout.lines
  const group = left.glyphs[0].shapeAtom.group
  group.charts = []
  group.images = [{ id: 'photo' }]
  const photos = layout.lines.map(line => ({ page: line.page, drawingGroupId: 'g', blockId: 'photo', groupInstanceKey: documentDrawingInstanceKey(line, line.glyphs[0]) }))
  left.target = { blockId: 'p' }; left.start = 0; left.end = 1; left.glyphs[0].end = 1
  const secondary = { ...left, page: 2, target: { blockId: 'q' }, glyphs: [{ offset: 0, end: 1, imageAtom: { imageId: 'photo', group } }] }
  layout.pageContent = [{ lines: [], images: [], cells: [] }, { lines: [left], images: photos, cells: [] }, { lines: [secondary], images: [], cells: [] }]
  const plan = { cells: new Set(), blocks: new Set(), span: () => ({ start: 0, end: 1 }) }
  assert.deepEqual(projectDocumentPrintSelection(layout, plan).images, [photos[0]])
  assert.throws(() => projectDocumentPrintSelection(layout, { ...plan, span: target => target.blockId === 'p' ? plan.span() : undefined }), /组合绘图/)
  const drawings = { glyph: glyph => !!glyph.shapeAtom, image: () => true, assertPlaced() {} }
  assert.deepEqual(projectDocumentPrintSelection(layout, { ...plan, drawings }).images, [photos[0]])
  assert.equal(right.column, 1)
})

test('shape format geometry follows the clicked instance within its story and page', () => {
  const [left, right] = documentLayoutShapes(repeated()), host = { kind: 'story', story: 'header', sectionId: 'first' }
  const header = { ...left, host }, earlier = { ...left, key: 'first', page: 0 }
  const instances = [header, earlier, left, right]
  assert.equal(documentShapeProjectionForInstance(instances, 's', undefined, right), right)
  assert.equal(documentShapeProjectionForInstance(instances, 's', undefined, { page: 1, key: 'old' }), undefined)
  assert.equal(documentShapeProjectionForInstance(instances, 's', host, right), header)
  assert.equal(documentShapeProjectionForInstance(instances, 's', { ...host, story: 'footer' }, right), undefined)
  assert.equal(documentShapeProjectionForInstance(instances, 's'), earlier)
})

test('print capture preserves the selected occurrence of shapes, charts and mixed groups', () => {
  const [left, right] = repeated().lines
  const key = documentDrawingInstanceKey(right, right.glyphs[0])
  for (const id of ['shape:s', 'chart:c', 'group:g']) {
    const instances = new Map([[id, { page: right.page, key: id === 'group:g' ? key : `${id}:${key}` }]])
    assert.equal(matchesPrint(instances, id, right, right.glyphs[0]), true)
    assert.equal(matchesPrint(instances, id, left, left.glyphs[0]), false)
    assert.equal(matchesPrint(instances, id, { ...right, page: 3 }, right.glyphs[0]), false)
    assert.equal(matchesPrint(undefined, id, left, left.glyphs[0]), true)
  }
})


test('wide nested table scrolling moves group bitmaps with their glyph without changing print identity', () => {
  const line = repeated().lines[1], atom = line.glyphs[0].shapeAtom
  Object.assign(line, { x: 100, y: 0, width: 20, height: 12, baseline: 10, sectionId: 'first', sectionFragment: 3,
    tableRootId: 'outer', tableWindowPath: ['inner'], tableInnerClip: { left: 0, width: 10 } })
  atom.group.images = [{ id: 'photo', geometry: atom.group.frame, image: { src: 'data:image/png;base64,AA==', alt: '' } }]
  const content = { lines: [line], cells: [], images: [], dividers: [] }
  const layout = { ...content, images: [], pageContent: [{ lines: [], cells: [], images: [], dividers: [] }, content] }
  appendDocumentGroupImages(layout)
  const key = documentDrawingInstanceKey(line, line.glyphs[0])
  const regions = new Map(['outer', 'inner'].map((id, depth) => [JSON.stringify([id, 1, 'first', 3, 1]),
    { tableId: id, depth, scrollLeft: depth ? 12.25 : 8.5, x: 0, y: 0, width: 120, height: 12 }]))
  const projected = projectDocumentTableViewports(layout, regions), scrolled = projected.lines[0]
  assert.equal(projected.images[0].x, layout.images[0].x - 20.75)
  assert.equal(projected.images[0], projected.pageContent[1].images[0])
  assert.deepEqual(projected.images[0].clip, scrolled.clip)
  assert.equal(documentDrawingInstanceKey(scrolled, scrolled.glyphs[0]), key)
  assert.equal(projected.images[0].groupInstanceKey, key)
  assert.equal(line.glyphs[0].drawingSourceX, undefined)
  assert.equal(matchesPrint(new Map([['group:g', { page: 1, key }]]), 'group:g', line, line.glyphs[0]), true)
})


test('a physical drawing keeps the original print address through horizontal pages and repeated projections', () => {
  const source = repeated(), right = source.lines[1], atom = right.glyphs[0].shapeAtom
  atom.group.images = [{ id: 'photo', geometry: atom.group.frame, image: { src: 'photo', alt: '' } }]
  const pages = [250, 180].map((width, index) => ({ x: index ? 55 : 20, y: index * 320 + 20, width, height: 300, index,
    sections: [], content: { x: 65, y: index * 320 + 30, width: 130, height: 280 } }))
  for (const line of source.lines) Object.assign(line, { x: line.glyphs[0].x, y: 0, width: 20, height: 12, baseline: 10 })
  Object.assign(source, { pages, cells: [], dividers: [], columnSeparators: [], pageHeaderFooters: [], headings: [],
    pageContent: [[], source.lines].map(lines => ({ lines, images: [], cells: [], dividers: [], columnSeparators: [] })) })
  appendDocumentGroupImages(source)
  const key = documentDrawingInstanceKey(right, right.glyphs[0])
  const horizontal = projectDocumentPagePresentation(source, { pageLayoutType: 'horizontal', pageMarginLeft: 7.25, pageMarginTop: 0 })
  const vertical = projectDocumentPagePresentation(horizontal, { pageMarginLeft: 1, pageMarginTop: 2 })
  for (const projection of [horizontal, vertical]) {
    const line = projection.lines[1], glyph = line.glyphs[0]
    assert.notEqual(glyph.x, right.glyphs[0].x)
    assert.notEqual(glyph.y, right.glyphs[0].y)
    assert.equal(documentDrawingInstanceKey(line, glyph), key)
    assert.equal(projection.images[1].groupInstanceKey, key)
    assert.equal(projection.pageContent[1].lines[1], line)
    assert.equal(matchesPrint(new Map([['group:g', { page: 1, key }]]), 'group:g', right, right.glyphs[0]), true)
  }
  assert.equal(right.glyphs[0].drawingSourceY, undefined)
})

test('print captures an exact top-level occurrence, never a nearby editing fallback', () => {
  const objects = documentDrawingCanvasObjects(createBlankDocument(), repeated())
  const right = documentDrawingAtPoint(objects, 105, 3), refs = [right.ref]
  const slot = { page: right.page, key: right.key }, affinity = new Map([['group:g', slot]])
  const captured = captureDocumentDrawingInstances(objects, refs, affinity)
  assert.deepEqual(captured.get('group:g'), slot)
  assert.throws(() => captureDocumentDrawingInstances(objects.filter(item => item !== right), refs, affinity))
  assert.throws(() => captureDocumentDrawingInstances([...objects, { ...right }], refs, affinity))
  assert.throws(() => captureDocumentDrawingInstances(objects, [objects.find(item => item.groupId).ref],
    new Map([['shape:s', { page: 1 }], ['chart:c', { page: 1 }]])))
  slot.page = 0
  assert.throws(() => captureDocumentDrawingInstances(objects, refs, affinity))
  assert.equal(captured.get('group:g').page, 1)
  assert.equal(captureDocumentDrawingInstances(objects, refs, new Map()), undefined)
  assert.deepEqual(captureDocumentDrawingInstances(objects, refs, new Map([['group:g', { page: 1 }]])).get('group:g'), { page: 1 })
})

test('dialog bounds every physical page and stores an independent copy of every selected occurrence', () => {
  const refs = [{ kind: 'image', id: 'a' }, { kind: 'image', id: 'b' }]
  const second = { page: 2 }, map = new Map([['image:a', { page: 0 }], ['image:b', second]])
  assert.throws(() => captureDocumentPrintDialogInstances(refs, map, 2))
  const snapshot = captureDocumentPrintDialogInstances(refs, map, 3)
  second.page = 1
  map.clear()
  assert.deepEqual([...snapshot], [['image:a', { page: 0 }], ['image:b', { page: 2 }]])
  assert.throws(() => captureDocumentPrintDialogInstances([refs[0], refs[0]], undefined, 3))
  assert.equal(captureDocumentPrintDialogInstances(refs, undefined, 3), undefined)
})


test('each printed group needs its own visible leaves at its physical anchor', () => {
  const layout = repeated(), [left, right] = layout.lines
  const photos = layout.lines.map(line => ({ blockId: 'photo', drawingGroupId: 'g', page: line.page,
    groupInstanceKey: documentDrawingInstanceKey(line, line.glyphs[0]) }))
  const leaves = new Map([['shape:s', 'group:g'], ['chart:c', 'group:g'], ['image:photo', 'group:g']])
  layout.pageContent = [{ images: [] }, { images: [...photos] }]
  const page = new Map([['group:g', { page: 1 }]])
  assert.doesNotThrow(() => assertDocumentPrintPlacements(layout, leaves, page))
  layout.pageContent[1].images.pop()
  assert.throws(() => assertDocumentPrintPlacements(layout, leaves, page))
  layout.pageContent[1].images.push({ ...photos[0] })
  assert.throws(() => assertDocumentPrintPlacements(layout, leaves, page))
  layout.pageContent[1].images = [photos[1]]
  layout.lines = [right]
  const exact = new Map([['group:g', { page: 1, key: photos[1].groupInstanceKey }]])
  assert.doesNotThrow(() => assertDocumentPrintPlacements(layout, leaves, exact))
  layout.lines = [left]
  assert.throws(() => assertDocumentPrintPlacements(layout, leaves, exact))
})


test('a shifted repeated group keeps its original column for editing while print rejects the stale coordinates', () => {
  const model = createBlankDocument(), layout = repeated()
  const old = documentDrawingAtPoint(documentDrawingCanvasObjects(model, layout), 105, 3)
  const shape = documentLayoutShapes(layout)[1]
  const preferred = new Map([['group:g', { page: old.page, key: old.key }]])
  layout.lines[1].glyphs[0].x += 17
  layout.lines[1].glyphs[0].y += 2
  layout.lines[1].clip.x += 17
  const objects = documentDrawingCanvasObjects(model, layout), current = documentDrawingSelectionInstances(objects, preferred)
  for (const kind of ['group', 'chart', 'shape']) assert.equal(current.find(item => item.ref.kind === kind).x, 117)
  assert.equal(documentShapeProjectionForInstance(documentLayoutShapes(layout), 's', undefined, shape).x, 117)
  assert.throws(() => captureDocumentDrawingInstances(objects, [old.ref], preferred))
  layout.lines[1].tableCellId = 'other'
  assert.equal(documentShapeProjectionForInstance(documentLayoutShapes(layout), 's', undefined, shape), undefined)
})


for (const change of ['row', 'column', 'both']) test(`a repeated drawing survives a ${change} change when a unique anchor stays`, () => {
  const model = createBlankDocument(), layout = repeated(), [, right] = layout.lines
  right.rowKey = 'right-row'
  const shape = documentLayoutShapes(layout)[1], old = documentDrawingAtPoint(documentDrawingCanvasObjects(model, layout), 105, 3)
  const preferred = new Map([['group:g', old]])
  if (change !== 'column') right.rowKey = 'new-row'
  if (change !== 'row') right.column = 3
  if (change !== 'both') right.glyphs[0].x += 8
  const objects = documentDrawingCanvasObjects(model, layout), order = documentDrawingSelectionInstances(objects, preferred)
  for (const kind of ['shape', 'group', 'chart']) assert.equal(order.find(item => item.ref.kind === kind).x, right.glyphs[0].x)
  assert.equal(documentShapeProjectionForInstance(documentLayoutShapes(layout), 's', undefined, shape).line, right)
  assert.throws(() => captureDocumentDrawingInstances(objects, [old.ref], preferred))
})

test('editing recovery avoids contradictory row and column matches and never crosses repeated header roles', () => {
  const [, right] = repeated().lines, glyph = right.glyphs[0]
  const key = patch => documentDrawingInstanceKey({ ...right, rowKey: 'row', ...patch }, glyph)
  const old = key({})
  assert.equal(documentDrawingReflowKey([key({ rowKey: 'other' }), key({ column: 4 })], old), undefined)
  for (const patch of [{ tableCellId: 'other' }, { repeatedHeader: false }, { sectionFragment: 9 }, { page: 3 }]) {
    assert.equal(documentDrawingReflowKey([key(patch)], old), undefined)
  }
  assert.equal(documentDrawingReflowKey([key({ column: 4 }), old], old), old)
})


test('editing identifies a unique intersection independently of traversal order and treats author IDs as opaque', () => {
  const [, line] = repeated().lines
  const key = (column, rowKey, x, author = '章:[1,2]:α') => `shape:${author}:` + documentDrawingInstanceKey(
    { ...line, column, rowKey, tableCellId: '格:[2,3]', fragmentIndex: 2 }, { offset: 0, x, y: 10 })
  const old = key(1, 'old', 9), moved = key(1, 'new', 9)
  const candidates = [key(1, 'other', 2), moved, key(3, 'other', 9), key(1, 'old', 9, 'other')]
  for (const order of [candidates, [...candidates].reverse()]) assert.equal(documentDrawingReflowKey(order, old), moved)
  assert.equal(documentDrawingReflowKey([key(1, 'old', 4), key(1, 'old', 5)], old), undefined)
  assert.equal(documentDrawingReflowKey([key(4, 'new', 5)], old), key(4, 'new', 5))
  assert.equal(documentDrawingReflowKey([key(4, 'new', 5, 'other')], old), undefined)
})


test('an ambiguous repeated primary cannot lend the first copy to editing or leave half of a mixed selection active', () => {
  const layout = repeated(), model = createBlankDocument()
  const objects = documentDrawingCanvasObjects(model, layout), root = documentDrawingAtPoint(objects, 105, 3)
  const shapes = documentLayoutShapes(layout), preferred = new Map([['group:g', root]])
  const other = { ...root, ref: { kind: 'shape', id: 'other' } }
  const leftOut = objects.filter(item => item.groupId)
  for (const invalid of [leftOut, [...objects, { ...root }], objects.map(item => ({ ...item, page: 0 }))]) {
    for (const sequence of [invalid, [...invalid].reverse()]) {
      const result = documentDrawingSelectionInstances([...sequence, other], preferred)
      assert.deepEqual(result, [other])
      assert.deepEqual(documentDrawingSelectedObjects(result, [other.ref, root.ref]), [])
      assert.deepEqual(documentDrawingSelectedObjects(result, [other.ref]), [other])
    }
  }
  assert.equal(documentShapeProjectionForInstance([...shapes, { ...shapes[1] }], 's', undefined, shapes[1]), undefined)
  assert.equal(documentShapeProjectionForInstance(shapes, 's', undefined, { page: 1 }), undefined)
  assert.equal(documentShapeProjectionForInstance(shapes, 's', undefined, { page: 2 }), undefined)
  assert.equal(documentShapeProjectionForInstance([shapes[0]], 's', undefined, { page: 1 }), shapes[0])
})


test('a reassigned flow slot blocks weak recovery to a neighbouring header copy in either order', () => {
  const [left, right] = repeated().lines
  const key = (line, x) => documentDrawingInstanceKey(line, { offset: 0, x, y: 0 })
  const old = key(right, 100), neighbour = key(left, 0), shifted = key(right, 118)
  for (const patch of [{ tableCellId: 'different' }, { repeatedHeader: false }]) {
    const occupied = key({ ...right, ...patch }, 118)
    for (const keys of [[neighbour, occupied], [occupied, neighbour]]) {
      assert.equal(documentDrawingReflowKey(keys, old), undefined)
      assert.equal(documentDrawingReflowKey([...keys, shifted], old), shifted)
    }
  }
  assert.equal(documentDrawingReflowKey([neighbour], old), neighbour)
})
