import assert from 'node:assert/strict'
import { test } from 'vitest'
import { captureSheetDrawingUiSession, type SheetDrawingUiState } from '../src/features/sheet-drawings/sheet-drawing-ui-session.ts'

// 未运行草稿：浮动工具和右键菜单拥有者合同；实际焦点和 IME 留待浏览器验收。
function fixture() {
  let value: SheetDrawingUiState = { host: {}, owner: {}, lifetime: 1, unitId: 'book', sheetId: 'data', sheet: {}, userId: 'editor',
    revision: 4, historyGeneration: 8, selection: [{ kind: 'image', id: 'a' }], imageIds: ['a'], active: true, blocked: false }
  const session = captureSheetDrawingUiSession(() => value)
  return { session, state: () => value, patch: (patch: Partial<SheetDrawingUiState>) => { value = { ...value, ...patch } } }
}

test('popup captures detached targets and accepts equivalent selection instances', () => {
  const f = fixture()
  f.patch({ selection: [{ kind: 'image', id: 'a' }], imageIds: ['a'] })
  assert.equal(f.session.current(), true)
  ;(f.state().selection as { kind: 'image'; id: string }[])[0]!.id = 'd'
  ;(f.state().imageIds as string[])[0] = 'd'
  assert.deepEqual(f.session.selection, [{ kind: 'image', id: 'a' }]); assert.deepEqual(f.session.imageIds, ['a'])
  assert.equal(f.session.current(), false)
})

for (const [name, patch] of [
  ['another Canvas host', { host: {} }], ['another Studio with the same IDs', { owner: {} }], ['away and back lifetime', { lifetime: 3 }],
  ['unit', { unitId: 'other' }], ['worksheet', { sheetId: 'other' }], ['user', { userId: 'peer' }],
  ['replaced history', { historyGeneration: 9 }], ['inactive', { active: false }], ['IME or modal blocking', { blocked: true }],
] as const) test(name + ' invalidates both commands and late focus restoration', () => {
  const f = fixture(); f.patch(patch)
  assert.equal(f.session.current(), false); assert.equal(f.session.targetCurrent(), false); assert.equal(f.session.canRestoreFocus(), false)
})

test('controlled right-click selection may change before a new popup captures it', () => {
  const f = fixture(); f.patch({ selection: [{ kind: 'shape', id: 'shape' }], imageIds: [] })
  assert.equal(f.session.current(), false); assert.equal(f.session.targetCurrent(), true); assert.equal(f.session.canRestoreFocus(), false)
})

test('commands reject replaced sheet or revision while one publication may restore the same selection focus', () => {
  const f = fixture(); f.patch({ revision: 5, sheet: {} })
  assert.equal(f.session.current(), false); assert.equal(f.session.targetCurrent(), false); assert.equal(f.session.canRestoreFocus(), true)
  f.patch({ revision: 6 }); assert.equal(f.session.canRestoreFocus(), false)
})

test('retiring a popup prevents commands while the guarded close may still restore focus', () => {
  const f = fixture(); f.session.retire()
  assert.equal(f.session.current(), false); assert.equal(f.session.targetCurrent(), false); assert.equal(f.session.canRestoreFocus(), true)
})
