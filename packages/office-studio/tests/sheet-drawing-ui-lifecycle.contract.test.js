import assert from 'node:assert/strict'
import { test } from 'vitest'
import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { sheetShapeWorkbook, shapeRef, json } from './fixtures/sheet-shape-model-fixture.js'
import { sheetDrawingWorkbook } from './fixtures/sheet-drawing-model-fixture.js'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { createSheetViewModelReader } from '../src/components/spreadsheet/sheet-view-model-reader.ts'
import { useSheetShapes } from '../src/components/spreadsheet/use-sheet-shapes.ts'
import { useSheetImages } from '../src/components/spreadsheet/use-sheet-images.ts'
import { useSheetDrawings } from '../src/components/spreadsheet/use-sheet-drawings.ts'
import { SHEET_SHAPE_COMMANDS } from '../src/api/sheet-shape-commands.ts'
import { SHEET_IMAGE_COMMANDS } from '../src/features/sheet-images/sheet-image-commands.ts'
import { SHEET_DRAWING_GROUP_COMMAND_IDS } from '../src/features/drawing-groups/index.ts'

// 未运行草稿：使用真实模型/规划器；原生输入与跨实例焦点留待浏览器验证。
function fixture(kind = 'shape') {
  const source = kind === 'image' ? sheetDrawingWorkbook() : sheetShapeWorkbook(),
    view = shallowRef(toExcelWorkbookView(source)), selected = ref(kind === 'image' ? [{ kind: 'image', id: 'a' }] : [shapeRef('first')]),
    active = ref(true), user = ref('editor'), sheetId = ref(source.activeSheetId), revision = ref(4), generation = ref(8), studio = shallowRef(),
    scope = effectScope(), publications = [], changes = [], focuses = [], notices = []
  let onFinish = () => true, onApply = () => {}, prepare
  const read = createSheetViewModelReader(() => view.value, () => revision.value, () => 'en-US')
  const context = { studio: () => studio.value, workbook: () => view.value, readModel: read, sheetId: () => sheetId.value,
    userId: () => user.value, active: () => active.value, selected: () => selected.value, selection: () => selected.value,
    selectedKey: () => 'A1', ranges: () => [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }], blocked: () => false,
    revision: () => revision.value, historyGeneration: () => generation.value, finishEdit: () => onFinish(),
    select: refs => { selected.value = refs }, applyView: next => { publications.push(json(next)); view.value = next; onApply() },
    changed: options => { if (!options?.current || options.current()) changes.push(json(view.value)) },
    prepareView: (next, previous) => prepare?.(next, previous) ?? next, focus: () => focuses.push(true), notify: message => notices.push(message) }
  const ui = scope.run(() => kind === 'image' ? useSheetImages(context) : kind === 'drawing' ? useSheetDrawings(context) : useSheetShapes(context))
  const api = () => ({ isDisposed: false, activeWorkbookId: source.id, editor: { state: { activeKind: 'workbook' },
    history: { captureSavepoint: () => ({ generation: generation.value }) } }, getWorkbookModel: read, getWorkbookRevision: () => revision.value })
  const run = input => kind === 'drawing' ? ui.runDrawingCommand(SHEET_DRAWING_GROUP_COMMAND_IDS.arrange, { arrangeType: 'front', ...input })
    : kind === 'image' ? ui.runImageCommand(SHEET_IMAGE_COMMANDS.update, { imageId: 'a', patch: { opacity: .4 }, ...input })
      : kind === 'property' ? ui.patchObject(shapeRef('first'), { description: 'changed' })
        : ui.run(SHEET_SHAPE_COMMANDS.text, { shapeId: 'first', text: { text: 'Changed' }, ...input })
  return { ui, run, source, view, selected, active, user, sheetId, revision, generation, studio, api, scope, publications, changes, focuses, notices,
    finish: callback => { onFinish = callback }, onApply: callback => { onApply = callback }, prepare: callback => { prepare = callback } }
}

for (const kind of ['drawing', 'image', 'shape', 'property']) for (const navigation of ['sheet', 'user', 'away-back'])
  test(kind + ' refuses a finishEdit consumer that changes ' + navigation, async () => {
    const h = fixture(kind), before = structuredClone(h.view.value)
    try {
      h.finish(() => {
        if (navigation === 'sheet') h.sheetId.value = 'other'
        else if (navigation === 'user') h.user.value = 'peer'
        else { h.active.value = false; h.active.value = true }
        return true
      })
      assert.equal(await h.run(), false); assert.deepEqual(h.view.value, before); assert.equal(h.publications.length, 0); assert.equal(h.changes.length, 0)
    } finally { h.scope.stop() }
  })

for (const kind of ['drawing', 'image', 'shape']) test(kind + ' standalone commands honor the Canvas content version and history token', async () => {
  const h = fixture(kind)
  try {
    assert.equal(await h.run({ expectedRevision: 3, expectedHistoryGeneration: 8 }), false)
    assert.equal(await h.run({ expectedRevision: 4, expectedHistoryGeneration: 7 }), false); assert.equal(h.publications.length, 0)
    assert.equal(await h.run({ expectedRevision: 4, expectedHistoryGeneration: 8 }), true); assert.equal(h.publications.length, 1); assert.equal(h.changes.length, 1)
  } finally { h.scope.stop() }
})

for (const kind of ['drawing', 'image']) for (const change of ['away-back', 'dispose', 'history'])
  test(kind + ' discards an asynchronously prepared candidate after ' + change, async () => {
    const h = fixture(kind), before = structuredClone(h.view.value); let release
    try {
      h.prepare(next => new Promise(resolve => { release = () => resolve(next) }))
      const pending = h.run(); assert.equal(typeof release, 'function')
      if (change === 'away-back') { h.active.value = false; h.active.value = true }
      else if (change === 'history') h.generation.value++
      else h.scope.stop()
      release(); assert.equal(await pending, false); assert.deepEqual(h.view.value, before); assert.equal(h.publications.length, 0); assert.equal(h.changes.length, 0)
    } finally { h.scope.stop() }
  })

test('unchanged shape text closes without publication; changed text commits one explicit owner', () => {
  const h = fixture()
  try {
    h.ui.openText('first'); assert.equal(h.ui.textDraft.value, 'First text'); h.ui.confirmText()
    assert.equal(h.ui.textOpen.value, false); assert.equal(h.publications.length, 0); assert.equal(h.changes.length, 0)
    h.ui.openText('first'); h.ui.textDraft.value = 'Changed once'; h.ui.confirmText()
    assert.equal(h.publications.length, 1); assert.equal(h.changes.length, 1)
    assert.equal(h.view.value.sheets[0].shapes.find(shape => shape.id === 'first').shapeData.text.text, 'Changed once')
  } finally { h.scope.stop() }
})

test('a text draft cannot follow selection to a different shape or survive a same-ID Studio replacement', () => {
  const h = fixture()
  try {
    h.ui.openText('first'); h.ui.textDraft.value = 'stale'; h.selected.value = [shapeRef('second')]; h.ui.targetId.value = 'second'; h.ui.confirmText()
    assert.equal(h.publications.length, 0)
    h.selected.value = [shapeRef('first')]; h.studio.value = h.api(); h.ui.openText('first'); h.ui.textDraft.value = 'old Studio'
    h.studio.value = h.api(); h.ui.confirmText(); assert.equal(h.ui.textOpen.value, false); assert.equal(h.publications.length, 0)
  } finally { h.scope.stop() }
})

test('an old shape close cannot steal focus after another popup opens and closes', async () => {
  const h = fixture()
  try {
    h.ui.openText('first'); h.ui.closeText(); h.ui.afterClose()
    h.ui.openText('second'); h.ui.closeText(); await nextTick(); assert.equal(h.focuses.length, 0)
    h.ui.afterClose(); await nextTick(); assert.equal(h.focuses.length, 1)
    h.ui.openText('first'); h.ui.closeText(); h.active.value = false; h.active.value = true; h.ui.afterClose(); await nextTick()
    assert.equal(h.focuses.length, 1)
  } finally { h.scope.stop() }
})

test('an old image close cannot restore focus after a new property dialog or same-ID Studio replacement', async () => {
  const h = fixture('image')
  try {
    h.ui.openImageEditor('a'); assert.ok(h.ui.editor.value); h.ui.cancelEditor(); h.ui.afterClose()
    h.ui.openImageEditor('d'); h.ui.cancelEditor(); await nextTick(); assert.equal(h.focuses.length, 0)
    h.ui.afterClose(); await nextTick(); assert.equal(h.focuses.length, 1)
    h.studio.value = h.api(); h.ui.openImageEditor('a'); assert.ok(h.ui.editor.value)
    h.studio.value = h.api(); h.ui.afterClose(); await nextTick(); assert.equal(h.ui.editor.value, undefined); assert.equal(h.focuses.length, 1)
  } finally { h.scope.stop() }
})
