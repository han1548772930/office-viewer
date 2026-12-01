import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { drawingAffineFromFrame, drawingAffinePoint, drawingAffineFrame } from '../src/domain/drawing-affine.ts'
import { OFFICE_EMBEDDED_SHEET_DRAWING } from '../src/domain/office-embedded-anchor.ts'
import { createSheetShape } from '../src/features/sheet-shapes/sheet-shape-authoring.ts'
import { sheetShapeWithPlacement } from '../src/features/sheet-shapes/sheet-shape-placement.ts'
import { sheetClipboardObjectAxes } from '../src/features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetEmbeddingHostPolicy } from '../src/features/sheet-workbench/sheet-embedding-host-policy.ts'
import { SheetEmbeddingAnchorCache, sheetEmbeddingLayouts, sheetEmbeddingLivePane, sheetEmbeddingToolbarPane, sheetEmbeddingSceneWithContentHeights } from '../src/features/sheet-workbench/sheet-embedding-layout.ts'
import { createSheetDrawingScene, applySheetDrawingTransaction } from '../src/features/sheet-drawings/sheet-drawing-host.ts'
import { planDrawingGroup, planDrawingSelectionTransform } from '../src/features/drawing-groups/index.ts'
import { drawingResizeHandleAllowed } from '../src/features/drawing-groups/drawing-transform-policy.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

const copy = value => JSON.parse(JSON.stringify(value)), ref = { kind: 'shape', id: 'embedding-shape' }
function setup(policy = {}) {
  const model = createBlankWorkbook(); model.id = 'host'; model.activeSheetId = 'host-sheet'
  const sheet = model.sheets[0]; sheet.id = model.activeSheetId; sheet.rowCount = 80; sheet.columnCount = 30
  sheet.defaultRowHeight = 24; sheet.defaultColumnWidth = 88; sheet.axisUnit = 'cssPixel'
  const shape = createSheetShape(sheet.id, { id: ref.id, preset: 'rect', width: 700, height: 350 })
  delete shape.placement; shape.geometry = drawingAffineFromFrame({ left: 50, top: 20, width: 700, height: 350 })
  shape.metadata = { [OFFICE_EMBEDDED_SHEET_DRAWING]: { version: 1, embeddingId: 'embed', childId: 'child',
    source: { unitType: 2, ref: { file: { kind: 'self' }, unit: { type: 'sheet', selector: 'child' } } } }, officeEmbedHostContext: policy }
  sheet.shapes = [shape]
  const cache = new SheetEmbeddingAnchorCache(), view = { width: 1100, height: 650, zoom: 1, scrollLeft: 0, scrollTop: 0 }
  const geometry = () => new SpreadsheetGeometry(toExcelWorkbookView(model).sheets[0])
  const scene = () => createSheetDrawingScene(model, sheet.id)
  const layouts = (expanded, currentScene = scene()) => sheetEmbeddingLayouts(sheet, currentScene, geometry(), view, 'editor', cache.read(sheet), expanded)
  return { model, sheet, shape, cache, view, geometry, scene, layouts }
}

test('four frozen projections intersect only their own pane and retain the uncut author frame', () => {
  const fixture = setup(); fixture.sheet.frozenRows = 4; fixture.sheet.frozenCols = 3
  Object.assign(fixture.view, { zoom: 1.25, scrollLeft: 150, scrollTop: 80 })
  const [layout] = fixture.layouts(), grid = fixture.geometry()
  assert.equal(layout.panes.length, 4); assert.equal(new Set(layout.panes.map(pane => pane.key)).size, 4)
  const boundaryX = grid.headerWidth + grid.columns.offset(3) * 1.25, boundaryY = grid.headerHeight + grid.rows.offset(4) * 1.25
  for (const pane of layout.panes) {
    assert.equal(pane.frame.width, 700); assert.equal(pane.frame.height, 350)
    assert.equal(pane.frame.matrix.e, grid.headerWidth + 50 * 1.25 - (pane.frozenX ? 0 : 150))
    assert.equal(pane.frame.matrix.f, grid.headerHeight + 20 * 1.25 - (pane.frozenY ? 0 : 80))
    assert.ok(pane.frozenX ? pane.clip.x + pane.clip.width <= boundaryX : pane.clip.x >= boundaryX)
    assert.ok(pane.frozenY ? pane.clip.y + pane.clip.height <= boundaryY : pane.clip.y >= boundaryY)
  }
})

test('preferred live pane is stable and falls back to the largest visible intersection', () => {
  const fixture = setup(); fixture.sheet.frozenRows = 4; fixture.sheet.frozenCols = 3
  const [layout] = fixture.layouts(), requested = layout.panes.find(pane => pane.frozenX && pane.frozenY)
  assert.equal(sheetEmbeddingLivePane(layout.panes, requested.key), requested)
  const largest = [...layout.panes].sort((a, b) => b.clip.width * b.clip.height - a.clip.width * a.clip.height)[0]
  assert.equal(sheetEmbeddingLivePane(layout.panes, 'missing'), largest)
  assert.equal(sheetEmbeddingLivePane([], requested.key), undefined)
})

test('scroll and zoom change projection while keeping anchor identity and runtime key', () => {
  const fixture = setup(), [before] = fixture.layouts()
  Object.assign(fixture.view, { zoom: 1.5, scrollLeft: 30, scrollTop: 20 })
  const [after] = fixture.layouts()
  assert.equal(before.key, after.key); assert.equal(before.anchor, after.anchor)
  assert.deepEqual(before.worldFrame, after.worldFrame); assert.notDeepEqual(before.panes, after.panes)
})

test('equal cloned authors keep one validated snapshot and changed sources create a new anchor', () => {
  const fixture = setup(), before = fixture.cache.read(fixture.sheet).get(ref.id)
  fixture.sheet.shapes = copy(fixture.sheet.shapes)
  assert.equal(fixture.cache.read(fixture.sheet).get(ref.id), before)
  fixture.sheet.shapes[0].metadata[OFFICE_EMBEDDED_SHEET_DRAWING].source.ref.unit.selector = 'replacement'
  const after = fixture.cache.read(fixture.sheet).get(ref.id)
  assert.notEqual(after, before); assert.equal(after.source.ref.unit.selector, 'replacement')
  fixture.sheet.shapes = []; assert.equal(fixture.cache.read(fixture.sheet).size, 0)
})

test('worksheet and overlapping range view denials omit the child without changing its author', () => {
  const fixture = setup(), author = structuredClone(fixture.shape)
  const rule = { id: 'private', permissionId: 'private', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView' }
  fixture.sheet.worksheetProtection = { ...rule, unitType: 'worksheet' }; assert.deepEqual(fixture.layouts(ref.id), [])
  fixture.sheet.worksheetProtection = undefined
  fixture.sheet.rangeProtectionRules = [{ ...rule, ranges: [{ startRow: 5, endRow: 5, startCol: 3, endCol: 3 }] }]
  assert.deepEqual(fixture.layouts(ref.id), []); assert.deepEqual(fixture.shape, author)
  fixture.sheet.rangeProtectionRules[0].viewState = 'othersCanView'; assert.equal(fixture.layouts().length, 1)
})

test('offscreen expansion retains the runtime, while visibility and permission revocation still remove it', () => {
  const fixture = setup(); fixture.view.scrollTop = 1600; fixture.view.scrollLeft = 1000
  assert.deepEqual(fixture.layouts(), [])
  const [expanded] = fixture.layouts(ref.id)
  assert.deepEqual(expanded.panes[0].clip, { x: 0, y: 0, width: 0, height: 0 }); assert.equal(expanded.panes[0].key, 'expanded-offscreen')
  fixture.shape.visible = false
  assert.deepEqual(fixture.layouts(ref.id), [])
})

test('hidden both-anchor axes project a reversible author instead of stretching a DOM bounding box', () => {
  const fixture = setup(), axes = sheetClipboardObjectAxes(fixture.model, fixture.sheet)
  fixture.sheet.shapes[0] = sheetShapeWithPlacement(fixture.shape, { kind: 'both', from: { row: 1, column: 1, columnOffset: 0, rowOffset: 0 },
    to: { row: 10, column: 6, columnOffset: 0, rowOffset: 0 } }, axes)
  const before = fixture.layouts()[0]; fixture.sheet.hiddenRows = [3, 4]; fixture.sheet.hiddenColumns = [2]
  const after = fixture.layouts()[0]
  assert.equal(drawingAffineFrame(after.worldFrame).width, drawingAffineFrame(before.worldFrame).width - 88)
  assert.equal(drawingAffineFrame(after.worldFrame).height, drawingAffineFrame(before.worldFrame).height - 48)
  assert.deepEqual(fixture.sheet.shapes[0].placement, { kind: 'both', from: { row: 1, column: 1, columnOffset: 0, rowOffset: 0 }, to: { row: 10, column: 6, columnOffset: 0, rowOffset: 0 } })
})

test('rotation and shear use the current grouped leaf geometry and inherited hidden state', () => {
  const fixture = setup(), other = createSheetShape(fixture.sheet.id, { id: 'other', preset: 'rect', width: 100, height: 80 })
  fixture.sheet.shapes.push(other)
  const group = planDrawingGroup(fixture.scene(), { selection: [ref, { kind: 'shape', id: 'other' }], groupId: 'group' })
  assert.equal(group.status, 'ready'); applySheetDrawingTransaction(fixture.model, fixture.sheet.id, group.transaction)
  const plan = planDrawingSelectionTransform(fixture.scene(), { selection: [{ kind: 'group', id: 'group' }], delta: { a: 0.95, b: 0.17, c: -0.12, d: 1.05, e: 100, f: 50 } })
  assert.equal(plan.status, 'ready'); applySheetDrawingTransaction(fixture.model, fixture.sheet.id, plan.transaction)
  const [layout] = fixture.layouts(), actual = fixture.scene().objects.find(object => object.ref.id === ref.id).geometry
  assert.deepEqual(layout.worldFrame, actual)
  const point = drawingAffinePoint(layout.panes[0].frame.matrix, 10, 20), world = drawingAffinePoint(actual.matrix, 10, 20)
  assert.equal(point.x, fixture.geometry().headerWidth + world.x); assert.equal(point.y, fixture.geometry().headerHeight + world.y)
  fixture.sheet.drawingState.groups[0].visible = false; assert.deepEqual(fixture.layouts(), [])
})

test('host transform lock rejects actual movement plans without disabling child view layout', () => {
  const fixture = setup({ allowTransform: false }), scene = fixture.scene()
  assert.equal(scene.objects[0].transformable, false); assert.equal(fixture.layouts().length, 1)
  assert.equal(planDrawingSelectionTransform(scene, { selection: [ref], delta: { a: 1, b: 0, c: 0, d: 1, e: 10, f: 20 } }).status, 'rejected')
})

test('disabled and height-auto dimensions reject resize plans while keeping rigid moves and rotations', () => {
  for (const resizeBehavior of ['disabled', 'height-auto']) {
    const fixture = setup({ resizeBehavior }), scene = fixture.scene(), object = scene.objects[0]
    assert.equal(planDrawingSelectionTransform(scene, { selection: [ref], delta: { a: 1, b: 0, c: 0, d: 1, e: 10, f: 20 } }).status, 'ready')
    assert.equal(planDrawingSelectionTransform(scene, { selection: [ref], delta: { a: 0, b: 1, c: -1, d: 0, e: 800, f: 0 } }).status, 'ready')
    assert.equal(planDrawingSelectionTransform(scene, { selection: [ref], delta: { a: 1, b: 0, c: 0, d: 1.2, e: 0, f: 0 } }).status, 'rejected')
    assert.equal(drawingResizeHandleAllowed([object], 's'), false)
    assert.equal(drawingResizeHandleAllowed([object], 'e'), resizeBehavior === 'height-auto')
  }
})

test('aspect-ratio validates displayed edges and permits matching uniform transforms', () => {
  const fixture = setup({ resizeBehavior: 'aspect-ratio', aspectRatio: 2 }), scene = fixture.scene()
  assert.equal(planDrawingSelectionTransform(scene, { selection: [ref], delta: { a: 1.2, b: 0, c: 0, d: 1, e: 0, f: 0 } }).status, 'rejected')
  assert.equal(planDrawingSelectionTransform(scene, { selection: [ref], delta: { a: 1.2, b: 0, c: 0, d: 1.2, e: 0, f: 0 } }).status, 'ready')
  assert.deepEqual(sheetEmbeddingHostPolicy(fixture.shape), { allowTransform: true, resizeBehavior: 'aspect-ratio', aspectRatio: 2, runtimeMountMode: 'always' })
})

test('automatic height changes layout and enclosing group frames without writing author metadata or geometry', () => {
  const fixture = setup({ resizeBehavior: 'height-auto', runtimeMountMode: 'stage2' })
  fixture.sheet.shapes.push(createSheetShape(fixture.sheet.id, { id: 'other', preset: 'rect', left: 800, top: 50, width: 100, height: 80 }))
  const grouped = planDrawingGroup(fixture.scene(), { selection: [ref, { kind: 'shape', id: 'other' }], groupId: 'automatic-height-group' })
  assert.equal(grouped.status, 'ready'); applySheetDrawingTransaction(fixture.model, fixture.sheet.id, grouped.transaction)
  const original = structuredClone(fixture.model)
  const scene = fixture.scene(), projected = sheetEmbeddingSceneWithContentHeights(fixture.sheet, scene, new Map([[ref.id, 560]]))
  assert.equal(projected.objects[0].geometry.height, 560); assert.equal(fixture.layouts(undefined, projected)[0].worldFrame.height, 560)
  assert.ok(projected.state.groups[0].frame.height > scene.state.groups[0].frame.height)
  assert.deepEqual(fixture.model, original); assert.equal(scene.objects[0].geometry.height, 350)
  assert.equal(sheetEmbeddingSceneWithContentHeights(fixture.sheet, scene, new Map()), scene)
  assert.equal(sheetEmbeddingSceneWithContentHeights(fixture.sheet, scene, new Map([[ref.id, NaN]])), scene)
})

test('missing or incompatible scenes and invalid viewports never publish a child host', () => {
  const fixture = setup(), scene = fixture.scene()
  assert.deepEqual(fixture.layouts(undefined, { ...scene, sheetId: 'other' }), [])
  fixture.view.width = 0; assert.deepEqual(fixture.layouts(ref.id), [])
  fixture.view.width = 1100; fixture.view.zoom = NaN; assert.deepEqual(fixture.layouts(ref.id), [])
})

test('one toolbar joins adjacent freeze clips that share a projection without mutating pane authors', () => {
  const frame = { width: 200, height: 150, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }
  const panes = [
    { key: 'frozen', frame, clip: { x: 0, y: 0, width: 80, height: 150 }, frozenX: true, frozenY: false },
    { key: 'scroll', frame, clip: { x: 80, y: 0, width: 120, height: 150 }, frozenX: false, frozenY: false },
  ]
  const before = structuredClone(panes), toolbar = sheetEmbeddingToolbarPane(panes, 'scroll')
  assert.deepEqual(toolbar.keys, ['frozen', 'scroll'])
  assert.deepEqual(toolbar.clip, { x: 0, y: 0, width: 200, height: 150 })
  assert.equal(toolbar.frame, frame)
  assert.deepEqual(panes, before)
})

test('a toolbar chooses real rotated strip pixels instead of an empty bounding-box intersection', () => {
  const scale = Math.SQRT1_2
  const frame = { width: 100, height: 120, matrix: { a: scale, b: scale, c: -scale, d: scale, e: 0, f: 0 } }
  const panes = [
    { key: 'empty-corner', frame, clip: { x: 40, y: 0, width: 30, height: 30 }, frozenX: true, frozenY: true },
    { key: 'visible-strip', frame: { ...frame, matrix: { ...frame.matrix, e: 100 } },
      clip: { x: 90, y: 20, width: 10, height: 10 }, frozenX: false, frozenY: true },
  ]
  assert.deepEqual(sheetEmbeddingToolbarPane(panes, 'empty-corner').keys, ['visible-strip'])
})

test('equal visible toolbar areas prefer the live pane and invisible strips keep its projection', () => {
  const frame = { width: 100, height: 120, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }
  const panes = [
    { key: 'first', frame, clip: { x: 0, y: 0, width: 50, height: 100 }, frozenX: true, frozenY: false },
    { key: 'live', frame: { ...frame, matrix: { ...frame.matrix, e: 200 } },
      clip: { x: 200, y: 0, width: 50, height: 100 }, frozenX: false, frozenY: false },
  ]
  assert.deepEqual(sheetEmbeddingToolbarPane(panes, 'live').keys, ['live'])
  for (const pane of panes) pane.clip.y = 80
  assert.deepEqual(sheetEmbeddingToolbarPane(panes, 'live').keys, ['live'])
  assert.deepEqual(sheetEmbeddingToolbarPane(panes).keys, ['first'])
  assert.equal(sheetEmbeddingToolbarPane([]), undefined)
})
