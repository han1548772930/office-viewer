import assert from 'node:assert/strict'
import { test } from 'vitest'
import { finishSheetDrawingHostEdit } from '../src/components/spreadsheet/sheet-drawing-command-host.ts'

// 未运行草稿：真实 finishEdit 消费者回调后的目标与权限身份合同。
function fixture() {
  const state = { view: { id: 'book' }, sheetId: 'data', userId: 'editor', active: true, generation: 8, selection: [{ kind: 'shape', id: 'shape' }] }
  const studio = { isDisposed: false, activeWorkbookId: 'book', editor: { state: { activeKind: 'workbook' },
    history: { captureSavepoint: () => ({ generation: state.generation }) } }, getWorkbookModel: () => ({ activeSheetId: state.sheetId }) }
  state.studio = studio
  const context = { studio: () => state.studio, workbook: () => state.view, sheetId: () => state.sheetId, active: () => state.active,
    userId: () => state.userId, finishEdit: () => true }
  return { state, studio, context }
}

test('finishing a valid cell draft may replace the view without retargeting the drawing command', () => {
  const f = fixture(); f.context.finishEdit = () => { f.state.view = { id: 'book', cells: { A1: 'draft' } }; return true }
  assert.equal(finishSheetDrawingHostEdit(f.context, () => f.state.selection), true)
})

for (const kind of ['Studio', 'unit', 'sheet', 'user', 'selection', 'history', 'inactive', 'disposed', 'kind']) test('finishEdit callback switching ' + kind + ' rejects the pending action', () => {
  const f = fixture(); f.context.finishEdit = () => {
    if (kind === 'Studio') f.state.studio = { ...f.studio }
    else if (kind === 'unit') f.state.view = { id: 'other' }
    else if (kind === 'sheet') f.state.sheetId = 'other'
    else if (kind === 'user') f.state.userId = 'peer'
    else if (kind === 'selection') f.state.selection = [{ kind: 'shape', id: 'other' }]
    else if (kind === 'history') f.state.generation++
    else if (kind === 'inactive') f.state.active = false
    else if (kind === 'disposed') f.studio.isDisposed = true
    else f.studio.editor.state.activeKind = 'document'
    return true
  }
  assert.equal(finishSheetDrawingHostEdit(f.context, () => f.state.selection), false)
})

test('an initially inactive or invalid edit never starts a second action', () => {
  const f = fixture(); let calls = 0; f.state.active = false; f.context.finishEdit = () => { calls++; return false }
  assert.equal(finishSheetDrawingHostEdit(f.context), false); assert.equal(calls, 0)
  f.state.active = true; assert.equal(finishSheetDrawingHostEdit(f.context), false); assert.equal(calls, 1)
})
