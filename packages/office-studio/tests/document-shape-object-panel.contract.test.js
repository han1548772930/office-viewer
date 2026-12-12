import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { effectScope, nextTick } from 'vue'
import { DOCUMENT_SHAPE_UI_COMMANDS as UI } from '../src/api/document-shape-editors.ts'
import { useDocumentShapes } from '../src/components/document/use-document-shapes.ts'
import { shapeFixture, insertShape } from './document-shape-fixture.js'

test('object drawer close is idempotent and independent of the format editor', async () => {
  const model = shapeFixture(), shape = insertShape(model), point = { blockId: 'body', offset: 0 }
  const scope = effectScope(); onTestFinished(() => scope.stop())
  let focused = 0
  const editor = scope.run(() => useDocumentShapes({ source: () => model, model: () => model, host: () => undefined,
    selection: () => ({ anchor: point, focus: point }), session: () => undefined, api: () => undefined,
    permission: () => ({ documentId: model.id, userId: 'editor' }), inactive: () => false, layout: () => undefined,
    execute: () => assert.fail('UI actions cannot edit content'), focus: () => focused++, navigate: () => false }))
  assert.equal(editor.dispatch(UI.objects, { shapeId: shape.id }), true)
  assert.equal(editor.dispatch(UI.objects, { value: 'close', unitId: 'other' }), false)
  assert.equal(editor.objectsOpen.value, true)
  assert.equal(editor.dispatch(UI.format, { shapeId: shape.id }), true)
  assert.equal(editor.dispatch(UI.objects, { value: 'close' }), true)
  editor.closed(); await nextTick()
  assert.equal(editor.objectsOpen.value, false); assert.equal(editor.formatOpen.value, true); assert.equal(focused, 0)
  editor.dispatch(UI.objects); editor.dispatch(UI.closeFormat)
  assert.equal(editor.objectsOpen.value, true); assert.equal(editor.formatOpen.value, false)
  editor.dispatch(UI.objects, { close: true }); editor.dispatch(UI.objects, { value: 'close' })
  editor.closed(); await nextTick()
  assert.equal(editor.selectedId.value, undefined); assert.equal(focused, 1)
})
