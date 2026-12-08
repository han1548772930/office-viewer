import assert from 'node:assert/strict'
import { test } from 'vitest'
import { effectScope, ref, toRaw } from 'vue'
import * as painterModule from '../src/components/spreadsheet/use-sheet-format-painter.ts'
import * as adapters from '../src/services/excelViewAdapter.ts'
import * as commands from '../src/features/sheet-workbench/sheet-format-painter-session.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { OfficeComputeClient } from '../src/compute/client.ts'
import { ComputeError } from '../src/compute/errors.ts'
import { sheetRangeTaskViews as taskViews } from '../src/compute/sheet-range-protocol.ts'
import { readSheetRangeOutput } from '../src/compute/sheet-range-tasks.ts'
import { calculateSheetRange } from '../src/compute/sheet-range.worker.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { installSheetRangeSubmit } from './fixtures/sheet-range-compute.js'

const copy = value => JSON.parse(JSON.stringify(toRaw(value)))
const range = (row, col, endRow = row, endCol = col) => ({ startRow: row, endRow, startCol: col, endCol })
function gate() {
  let entered, release
  const started = new Promise(resolve => { entered = resolve })
  const waiting = new Promise(resolve => { release = resolve })
  return { started, release, async prepare(candidate) { entered(); await waiting; return candidate } }
}
async function enterPrepare(started, applying) {
  await Promise.race([started, applying.then(() => { throw new Error('The format painter completed without preparing a changed workbook') })])
}
function setup(options = {}) {
  const model = createBlankWorkbook(); model.id = 'standalone-painter-host'; model.calculationMode = 'manual'
  const sheet = model.sheets[0]; sheet.rowCount = 30; sheet.columnCount = 20
  sheet.cells['0:0'] = createCell(0, 0, 12)
  setSheetCellStyleProperties(sheet.cells['0:0'], { fill: '#abcdef', font: { bold: true } })
  sheet.cells['0:1'] = createCell(0, 1, 'source neighbour')
  sheet.cells['3:3'] = createCell(3, 3, .25); sheet.cells['3:4'] = createCell(3, 4, 'target neighbour')
  sheet.cells['10:13'] = createCell(10, 13, 'outside')
  if (options.merged) sheet.mergedRanges = [range(0, 0, 0, 1)]
  const view = ref(adapters.toExcelWorkbookView(model)), ranges = ref([range(0, 0, 0, options.merged ? 1 : 0)])
  assert.equal(view.value.sheets[0].cells.A1.background, '#abcdef', 'the adapter must see an authored source style')
  const active = ref(true), emitted = [], scope = effectScope()
  const subject = scope.run(() => painterModule.useSheetFormatPainter({
    studio: () => undefined, workbook: () => view.value, sheetId: () => sheet.id, ranges: () => ranges.value,
    userId: () => 'local-user', region: () => 'zh-CN', active: () => active.value, editing: () => false,
    canStart: () => true, hasObjectSelection: () => false,
    prepareView: options.prepare ?? (candidate => candidate),
    prepareManualWorkerView: options.prepareManualWorkerView,
    rangeTask: options.rangeTask,
    applyView: candidate => { view.value = candidate; options.afterApply?.(view.value) },
    changed: (recalculate, lease) => {
      if (lease?.current && !lease.current()) return
      emitted.push({ recalculate, workbook: copy(view.value) })
      options.afterChange?.(view.value, lease)
    },
    selection: value => { ranges.value = value }, focus: () => {}, notify: message => { throw new Error(message) },
  }))
  const activate = () => subject.runFormatPainterCommand(commands.SHEET_FORMAT_PAINTER_COMMANDS.activate)
  const apply = () => subject.runFormatPainterCommand(commands.SHEET_FORMAT_PAINTER_COMMANDS.apply, { ranges: [range(3, 3)] })
  const dispose = () => { subject.clearPainterSession(); scope.stop() }
  return { subject, view, ranges, emitted, activate, apply, dispose }
}

test('a standalone reactive view publishes one complete format edit and retains authored values', async () => {
  const owner = setup()
  try {
    const before = copy(owner.view.value)
    assert.equal(await owner.activate(), true); assert.equal(await owner.apply(), true)
    assert.equal(owner.emitted.length, 1); assert.equal(owner.emitted[0].recalculate, false)
    assert.equal(owner.view.value.sheets[0].cells.D4.background, '#abcdef')
    assert.equal(owner.view.value.sheets[0].cells.D4.rawValue, before.sheets[0].cells.D4.rawValue)
    assert.deepEqual(owner.view.value.sheets[0].cells.N11, before.sheets[0].cells.N11)
    assert.equal(owner.subject.painterActive.value, false)
  } finally { owner.dispose() }
})

test('standalone manual calculation prepares the accepted painter result directly from Worker author cells', async () => {
  const compute = new OfficeComputeClient()
  const { requests } = installSheetRangeSubmit(compute, { ComputeError, taskViews, readSheetRangeOutput, calculateSheetRange, createWasmTaskControl })
  const owner = setup({
    rangeTask: { compute, run: (_label, action) => action({}), cancel() {} },
    prepare: () => { throw new Error('The manual Worker candidate should be projected only once') },
    async prepareManualWorkerView(model, previous, check) {
      check()
      assert.equal(previous.sheets[0].cells['3:3'].style.fill, null)
      assert.equal(model.sheets[0].cells['3:3'].style.fill, '#abcdef')
      assert.equal(model.sheets[0].cells['3:3'].value, .25)
      return adapters.toExcelWorkbookViewAsync(model, { check })
    },
  })
  try {
    assert.equal(await owner.activate(), true)
    assert.equal(await owner.subject.runFormatPainterCommand(commands.SHEET_FORMAT_PAINTER_ASYNC_COMMANDS.apply, { ranges: [range(3, 3)] }), true)
    assert.equal(requests.length, 1)
    assert.equal(owner.emitted.length, 1)
    assert.equal(owner.emitted[0].workbook.sheets[0].cells.D4.background, '#abcdef')
    assert.equal(owner.subject.painterActive.value, false)
  } finally { owner.dispose(); compute.dispose() }
})

test('an unrelated in-place author edit during async preparation rejects the complete older painter candidate', async () => {
  const wait = gate(), owner = setup({ prepare: wait.prepare })
  try {
    await owner.activate(); const applying = owner.apply(); await enterPrepare(wait.started, applying)
    owner.view.value.sheets[0].cells.N11.value = 'new in-place author'; owner.view.value.sheets[0].cells.N11.rawValue = 'new in-place author'
    const current = copy(owner.view.value); wait.release()
    assert.equal(await applying, false); assert.deepEqual(copy(owner.view.value), current)
    assert.equal(owner.emitted.length, 0); assert.equal(owner.subject.formatPainterCanvas.value.mode, 'once')
  } finally { wait.release(); owner.dispose() }
})

test('a same-ID replacement revokes the preparation owner even when every serialized field remains equal', async () => {
  const wait = gate(), owner = setup({ prepare: wait.prepare })
  try {
    await owner.activate(); const applying = owner.apply(); await enterPrepare(wait.started, applying)
    const replacement = copy(owner.view.value); owner.view.value = replacement; wait.release()
    await assert.rejects(applying, /宿主或会话已更改/)
    assert.deepEqual(copy(owner.view.value), replacement); assert.equal(owner.emitted.length, 0)
  } finally { wait.release(); owner.dispose() }
})

test('canceling a painter session during preparation leaves the entire standalone author untouched', async () => {
  const wait = gate(), owner = setup({ prepare: wait.prepare })
  try {
    const before = copy(owner.view.value)
    await owner.activate(); const applying = owner.apply(); await enterPrepare(wait.started, applying)
    owner.subject.clearPainterSession(); wait.release()
    await assert.rejects(applying, /宿主或会话已更改/)
    assert.deepEqual(copy(owner.view.value), before); assert.equal(owner.emitted.length, 0)
    assert.equal(owner.subject.painterActive.value, false)
  } finally { wait.release(); owner.dispose() }
})

test('a merge confirmation rejects a changed nested author before discarding any target content', async () => {
  const owner = setup({ merged: true })
  try {
    await owner.activate(); assert.equal(await owner.apply(), false)
    const request = owner.subject.painterRequest.value; assert.ok(request)
    owner.view.value.sheets[0].cells.N11.rawValue = 'changed while confirmation was open'
    const before = copy(owner.view.value)
    await assert.rejects(owner.subject.runFormatPainterCommand(commands.SHEET_FORMAT_PAINTER_COMMANDS.confirm,
      { requestId: request.requestId }), /工作簿已更改/)
    assert.deepEqual(copy(owner.view.value), before); assert.equal(owner.emitted.length, 0)
    assert.equal(owner.view.value.sheets[0].cells.E4.rawValue, 'target neighbour')
  } finally { owner.dispose() }
})

test('a publication observer can revoke the complete content lease by changing a nested authored field', async () => {
  let observedLease
  const owner = setup({ afterChange(view, lease) {
    assert.equal(lease.current(), true)
    view.sheets[0].cells.N11.rawValue = 'observer edit'; observedLease = lease
  } })
  try {
    await owner.activate(); assert.equal(await owner.apply(), true)
    assert.equal(owner.emitted.length, 1); assert.equal(observedLease.current(), false)
    assert.equal(owner.view.value.sheets[0].cells.N11.rawValue, 'observer edit')
  } finally { owner.dispose() }
})
