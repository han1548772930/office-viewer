// Handle gesture commit increment; implementation and history have not been executed.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { SHEET_SHAPE_COMMANDS } from '../src/api/sheet-shape-commands.ts'
import { bindSheetDrawingSelection } from '../src/api/sheet-drawing-selection.ts'
import { shapeAtEditHandle, shapeEditControls } from '../src/features/sheet-shapes/shape-edit-handles.ts'
import { json, sheetShapeWorkbook, shapeRef } from './fixtures/sheet-shape-model-fixture.mjs'

function fixture(t) {
  const model = sheetShapeWorkbook(), studio = new OfficeStudio({ workbook: model, currentUserId: 'editor' }), api = FOffice.newAPI(studio), book = api.getActiveWorkbook()
  api.setActiveKind('workbook'); let selected = [shapeRef('first')]
  const binding = bindSheetDrawingSelection(studio, model.id, () => ({ sheetId: 'data', refs: selected }), value => { selected = json(value.refs) })
  t.onTestFinished(() => { binding.dispose(); studio.dispose() })
  const current = () => studio.getWorkbookModel(model.id), count = () => studio.editor.history.units[model.id]?.undo.length ?? 0
  return { studio, api, book, current, count, select: refs => { selected = refs }, input: () => ({ unitId: model.id, sheetId: 'data', shapeId: selected[0].id,
    expectedRevision: studio.getWorkbookRevision(model.id), expectedHistoryGeneration: studio.editor.history.captureSavepoint(model.id).generation, expectedSelection: json(selected), host: { unitId: model.id, sheetId: 'data' } }) }
}

test('an accepted handle source patch makes one content entry and survives undo/redo/reopen', t => {
  const f = fixture(t), before = json(f.current()), count = f.count(), shape = f.current().sheets[0].shapes[0],
    preview = shapeAtEditHandle(shape, { kind: 'adjust', index: 0 }, { x: 120, y: 80 }, { shapes: f.current().sheets[0].shapes })
  assert.equal(f.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { ...f.input(), patch: { source: preview.source } }), true)
  assert.equal(f.count(), count + 1); const after = json(f.current())
  f.book.undo(); assert.deepEqual(json(f.current()), before); f.book.redo(); assert.deepEqual(json(f.current()), after)
  const reopened = new OfficeStudio({ workbook: after }); try { assert.deepEqual(json(reopened.getWorkbookModel(after.id)), after) } finally { reopened.dispose() }
})

test('an endpoint patch keeps its world point and binding through history', t => {
  const f = fixture(t); f.select([shapeRef('connector')]); const before = json(f.current()), shapes = f.current().sheets[0].shapes, connector = shapes[2], count = f.count(),
    preview = shapeAtEditHandle(connector, { kind: 'endpoint', end: 'start' }, { x: 350, y: 360 }, { shapes }, { skipBinding: true })
  assert.equal(f.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { ...f.input(), patch: { shapeData: preview.shapeData } }), true); assert.equal(f.count(), count + 1)
  const point = shapeEditControls(f.current().sheets[0].shapes[2], { shapes: f.current().sheets[0].shapes }).find(control => control.handle.kind === 'endpoint' && control.handle.end === 'start')
  assert.deepEqual(point.world, { x: 350, y: 360 }); assert.equal(point.bound, false)
  const after = json(f.current()); f.book.undo(); assert.deepEqual(json(f.current()), before); f.book.redo(); assert.deepEqual(json(f.current()), after)
})

test('the captured selection must still match before a handle can publish', t => {
  const f = fixture(t), captured = f.input(), before = json(f.current()), count = f.count(); f.select([shapeRef('second')])
  assert.throws(() => f.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { ...captured, patch: { source: { kind: 'preset', preset: 'roundRect', adjustments: { adj: 30000 } } } }), /选区|改变|更改/)
  assert.deepEqual(json(f.current()), before); assert.equal(f.count(), count)
})

test('a Before listener cannot redirect the captured handle owner by changing selection', t => {
  const f = fixture(t), before = json(f.current()), count = f.count(), listener = f.api.addEvent(f.api.Event.BeforeCommandExecute, event => { if (event.id === SHEET_SHAPE_COMMANDS.update) f.select([shapeRef('second')]) })
  t.onTestFinished(() => listener.dispose())
  assert.throws(() => f.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { ...f.input(), patch: { source: { kind: 'preset', preset: 'roundRect', adjustments: { adj: 30000 } } } }), /选区|改变|更改/)
  assert.deepEqual(json(f.current()), before); assert.equal(f.count(), count)
})

test('an unchanged control source and an obsolete history generation both avoid a new entry', t => {
  const f = fixture(t), before = json(f.current()), count = f.count()
  assert.equal(f.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { ...f.input(), patch: { source: json(f.current().sheets[0].shapes[0].source) } }), false)
  const input = f.input(); input.expectedHistoryGeneration++
  assert.throws(() => f.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { ...input, patch: { name: 'stale edit' } }))
  assert.deepEqual(json(f.current()), before); assert.equal(f.count(), count)
})
