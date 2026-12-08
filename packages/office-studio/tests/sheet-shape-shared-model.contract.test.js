import assert from 'node:assert/strict'
import { test } from 'vitest'
import { effectScope, ref } from 'vue'
import { sheetShapeWorkbook, json, shapeRef } from './fixtures/sheet-shape-model-fixture.js'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { createSheetViewModelReader } from '../src/components/spreadsheet/sheet-view-model-reader.ts'
import { useSheetShapes } from '../src/components/spreadsheet/use-sheet-shapes.ts'
import { SHEET_SHAPE_COMMANDS } from '../src/api/sheet-shape-commands.ts'

function host(protectedRange = false) {
  const model = sheetShapeWorkbook()
  if (protectedRange) model.sheets[0].rangeProtectionRules = [{ id: 'private', permissionId: 'private', ownerUserId: 'owner',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView',
    ranges: [{ startRow: 0, endRow: 100, startCol: 0, endCol: 30 }] }]
  const view = ref(toExcelWorkbookView(model)), selected = ref([shapeRef('first')]), revision = ref(0), scope = effectScope()
  const read = createSheetViewModelReader(() => view.value, () => revision.value, () => 'en-US'), snapshots = []
  const ui = scope.run(() => useSheetShapes({ studio: () => undefined, workbook: () => view.value, readModel: read,
    sheetId: () => 'data', userId: () => 'editor', active: () => true, selected: () => selected.value,
    select: value => { selected.value = value }, finishEdit: () => true, focus() {},
    applyView: value => { snapshots.push(json(value)); view.value = value }, changed: () => { revision.value++ } }))
  return { read, ui, snapshots, scope }
}

for (const kind of ['shape', 'properties']) test(`${kind} commits a detached candidate and retains the shared baseline`, () => {
  const h = host(), baseline = h.read(), before = structuredClone(baseline)
  try {
    const changed = kind === 'shape' ? h.ui.run(SHEET_SHAPE_COMMANDS.text, { shapeId: 'first', text: { text: 'edited' } })
      : h.ui.patchObject(shapeRef('first'), { description: 'edited' })
    assert.equal(changed, true); assert.equal(h.snapshots.length, 1)
    assert.deepEqual(baseline, before)
    const shape = h.read().sheets[0].shapes.find(item => item.id === 'first')
    assert.equal(kind === 'shape' ? shape.shapeData.text.text : shape.description, 'edited')
    assert.notEqual(h.read(), baseline)
  } finally { h.scope.stop() }
})

for (const kind of ['shape', 'properties']) test(`${kind} permission rejection leaves the shared baseline and publication unchanged`, () => {
  const h = host(true), baseline = h.read(), before = structuredClone(baseline)
  try {
    const changed = kind === 'shape' ? h.ui.run(SHEET_SHAPE_COMMANDS.text, { shapeId: 'first', text: { text: 'denied' } })
      : h.ui.patchObject(shapeRef('first'), { description: 'denied' })
    assert.equal(changed, false); assert.match(h.ui.error.value, /权限/)
    assert.equal(h.snapshots.length, 0); assert.equal(h.read(), baseline); assert.deepEqual(baseline, before)
  } finally { h.scope.stop() }
})
