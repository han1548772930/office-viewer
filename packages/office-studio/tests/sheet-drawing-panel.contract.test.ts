import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetDrawingPanelFrame, sheetDrawingPanelValues } from '../src/features/sheet-drawings/sheet-drawing-panel.ts'
import { planDrawingSelectionTransform } from '../src/features/drawing-groups/index.ts'

const geometry = { width: 100, height: 60, matrix: { a: 2, b: 0, c: .5, d: -1, e: 35, f: 250 } }
const near = (actual: number, expected: number) => assert.ok(Math.abs(actual - expected) < 1e-7, `${actual} != ${expected}`)
test('full turns are no-ops and quarter turns keep the drawing axes exact', () => {
  assert.equal(sheetDrawingPanelFrame(geometry, 'angle', -360, false), geometry)
  const rotated = sheetDrawingPanelFrame(geometry, 'angle', 90, false)
  assert.ok(rotated.matrix.a === 0)
  assert.equal(sheetDrawingPanelFrame(rotated, 'angle', -270, false), rotated)
  assert.equal(sheetDrawingPanelFrame(rotated, 'angle', 0, false).matrix.a, geometry.matrix.a)
})
test('panel rotation and locked sizing preserve reflected shear, center and native dimensions', () => {
  const before = sheetDrawingPanelValues(geometry)
  const rotated = sheetDrawingPanelFrame(geometry, 'angle', 90, false)
  const after = sheetDrawingPanelValues(rotated)
  near(after.angle, 90); near(after.left, before.left); near(after.top, before.top)
  near(rotated.matrix.c, 1); near(rotated.matrix.d, .5)
  const resized = sheetDrawingPanelFrame(rotated, 'width', 400, true)
  const values = sheetDrawingPanelValues(resized)
  near(values.height, before.height * 2); near(values.width, 400)
  near(values.left, before.left); near(values.top, before.top)
  assert.equal(resized.width, geometry.width); assert.equal(resized.height, geometry.height)
  assert.equal(sheetDrawingPanelFrame(resized, 'width', values.width, false), resized)
  assert.throws(() => sheetDrawingPanelFrame(geometry, 'angle', Infinity, true))
  assert.throws(() => sheetDrawingPanelFrame(geometry, 'width', 40, true))
})

test('a grouped child edit updates ancestor geometry and rejects locked leaves', () => {
  const child = { kind: 'image', id: 'a' } as const, sibling = { kind: 'chart', id: 'c' } as const
  const group = { kind: 'group', id: 'g' } as const
  const scene = { sheetId: 's', state: { version: 1 as const, revision: 1, rootOrder: [group],
    groups: [{ id: 'g', members: [child, sibling], frame: geometry }] },
    objects: [child, sibling].map(ref => ({ ref, sheetId: 's', geometry, editable: true })) }
  const frame = sheetDrawingPanelFrame(geometry, 'left', 325, false)
  const plan = planDrawingSelectionTransform(scene, { selection: [child], frame })
  assert.equal(plan.status, 'ready')
  if (plan.status === 'ready') {
    assert.deepEqual(plan.transaction.geometryChanges.map(item => item.ref), [child])
    near(sheetDrawingPanelValues(plan.transaction.geometryChanges[0]!.after).left, 325)
    assert.ok(plan.transaction.affectedRefs.some(ref => ref.id === group.id))
  }
  scene.objects[0]!.editable = false
  assert.equal(planDrawingSelectionTransform(scene, { selection: [child], frame }).status, 'rejected')
})
