import assert from 'node:assert/strict'
import { test } from 'vitest'
import { DocumentDrawingControlOwner } from '../src/features/document/controllers/document-drawing-controls.ts'
import { documentShapeCanvasControlAt, documentShapeCanvasHandles, documentShapeCanvasTransformer } from '../src/features/document/controllers/document-shape-canvas.ts'
import { documentImageCanvasHandleAt } from '../src/features/document/controllers/document-image-canvas.ts'
import { documentImageFrameGeometry, documentImageRotationHandle } from '../src/features/document/layout/document-image-layout.ts'
import { calcDocumentFitToWidthScale, resolveDocumentViewScale } from '../src/features/document/layout/document-view-scale.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'

// Deferred real geometry contracts. Effective fit zoom is separate from the
// user's 10–400% preference; no browser/backend acceptance is claimed here.
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-8, `${actual} != ${expected}`)
const frame = { x: 200, y: 500, width: 2400, height: 1600 }
const geometry = documentImageFrameGeometry(frame)
const view = { offset: { x: 70, y: 20 }, bounds: { left: 0, top: 0, right: 10000, bottom: 10000 } }

test('fit zoom below the user range retains the prepared screen gaps, sizes and mouse/touch hits', () => {
  const owner = new DocumentDrawingControlOwner(), before = structuredClone(geometry)
  for (const zoom of [2, 5, 9, 50, 100]) {
    const scale = zoom / 100, prepared = owner.prepare([{ key: 'drawing', geometry, handles: true }], zoom, view).get('drawing')
    const east = prepared.controls.find(control => control.kind === 'e')
    near((east.x - frame.x - frame.width) * scale, 2.25)
    near(east.width * scale, 5); near(east.height * scale, 16)
    near((prepared.outline[0].x - frame.x) * scale, -3.5)
    assert.equal(documentShapeCanvasControlAt(prepared.controls, east.x, east.y, zoom)?.kind, 'e')
    assert.equal(documentImageCanvasHandleAt(frame, east.x, east.y, zoom, view), 'e')
    assert.equal(documentShapeCanvasControlAt(prepared.controls, east.x + 20 / scale, east.y, zoom), undefined)
    assert.equal(documentShapeCanvasControlAt(prepared.controls, east.x + 20 / scale, east.y, zoom, 'touch')?.kind, 'e')
    assert.equal(documentShapeCanvasControlAt(prepared.controls, east.x + 23 / scale, east.y, zoom, 'touch'), undefined)
  }
  assert.deepEqual(geometry, before)
})

test('all selected drawings project collision obstacles with the actual fit scale', () => {
  const fit = calcDocumentFitToWidthScale({ availableWidth: 500, baseWidth: 1000, options: { mode: 'fit-width', paddingX: 0, minScale: 0 } })
  const userZoom = 10, zoom = resolveDocumentViewScale(userZoom, fit), scale = zoom / 100
  assert.equal(userZoom, 10); assert.equal(zoom, 5)
  const targets = [{ key: 'a', geometry, handles: true }, {
    key: 'b', geometry: { ...geometry, matrix: { ...geometry.matrix, e: 2200, f: 2300 } }, handles: true,
  }]
  const obstacles = targets.flatMap(target => documentShapeCanvasHandles(target, zoom).filter(control => control.kind !== 'rotate'))
    .map(control => ({ x: view.offset.x + control.x * scale, y: view.offset.y + control.y * scale,
      radius: Math.hypot(control.width, control.height) * scale / 2 }))
  const actual = new DocumentDrawingControlOwner().prepare(targets, zoom, view)
  for (const target of targets) assert.deepEqual(actual.get(target.key), documentShapeCanvasTransformer(target, zoom, { ...view, obstacles }, true))
})

test('the public image rotation candidate keeps the same gap at effective fit zoom', () => {
  for (const zoom of [2, 5, 9, 100]) {
    const handle = documentImageRotationHandle(frame, zoom), scale = zoom / 100
    near((handle.y - frame.y - frame.height) * scale, 41)
    near((handle.stemY - frame.y - frame.height) * scale, 3)
  }
})

test('a zero fit scale has no inverse controls, hit target or invalid drawing preview', () => {
  const controls = documentShapeCanvasTransformer({ geometry }, 5, view).controls
  assert.deepEqual(documentShapeCanvasTransformer({ geometry }, 0, view), { outline: [], controls: [] })
  assert.equal(documentShapeCanvasControlAt(controls, controls[0].x, controls[0].y, 0, 'touch'), undefined)
  assert.deepEqual(new DocumentDrawingControlOwner().prepare([{ key: 'drawing', geometry, handles: true }], 0, view).get('drawing'), { outline: [], controls: [] })
  const candidate = documentImageRotationHandle(frame, 0)
  assert.ok(Object.values(candidate).every(Number.isFinite))
  const layout = new Proxy({}, { get() { throw new Error('An invisible scene must not traverse physical pages') } })
  const scene = sceneFromDocument({}, layout, { width: 300, height: 200, scrollLeft: 0, scrollTop: 0, zoom: 0 }, {
    interactionTheme: { background: '#123456' }, drawingPreview: { refs: [{ kind: 'shape', id: 'shape' }], transform: geometry.matrix },
  })
  assert.deepEqual(scene, { width: 300, height: 200, background: '#123456', commands: [] })
})
