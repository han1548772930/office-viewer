import assert from 'node:assert/strict'
import { effectScope, shallowRef } from 'vue'
import { test } from 'vitest'
import { useSheetRangeTask, sheetPasteWorkArea } from '../src/components/spreadsheet/use-sheet-range-task.ts'
import { deferred } from './fixtures/sheet-range-compute.js'

// Drafts for task lifecycle. DOM/IME/native clipboard acceptance is deliberately separate.
test('progress is monotonic and the cancel action keeps a pending preparation from returning a result', async () => {
  const target = shallowRef('data'), scope = effectScope(), task = scope.run(() => useSheetRangeTask(() => target.value)), gate = deferred()
  const pending = task.run('填充', async options => {
    options.onProgress({ ratio: .7, processed: 70, total: 100 }); options.onProgress({ ratio: .2, processed: 20, total: 100 })
    await gate.promise; return 'candidate'
  })
  assert.equal(task.state.value.percent, 70); task.cancel(); gate.resolve()
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_CANCELLED'); assert.equal(task.state.value, undefined)
  scope.stop()
})
test('a new task cancels the old task and an old finally cannot clear current progress', async () => {
  const scope = effectScope(), task = scope.run(() => useSheetRangeTask(() => 'data')), old = deferred(), next = deferred()
  const first = task.run('旧任务', () => old.promise), second = task.run('新任务', () => next.promise)
  old.resolve(1); await assert.rejects(() => first, error => error.code === 'COMPUTE_CANCELLED')
  assert.equal(task.state.value.label, '新任务'); next.resolve(2); assert.equal(await second, 2); scope.stop()
})
test('reactive sheet/identity navigation revokes the task even if its producer ignores the signal', async () => {
  const scope = effectScope(), target = shallowRef('data'), task = scope.run(() => useSheetRangeTask(() => target.value)), gate = deferred()
  const pending = task.run('粘贴', () => gate.promise); target.value = 'other'; gate.resolve('obsolete')
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_CANCELLED'); scope.stop()
})

test('a published API transaction remains accepted after its selection notification revokes the UI lease', async () => {
  const scope = effectScope(), target = shallowRef('one-cell'), task = scope.run(() => useSheetRangeTask(() => target.value))
  const accepted = await task.run('格式刷', async () => { target.value = 'expanded-selection'; return true }, { committed: result => result === true })
  assert.equal(accepted, true); assert.equal(task.state.value, undefined)
  const gate = deferred(), pending = task.run('候选', () => gate.promise, { committed: result => result === true })
  target.value = 'other-cell'; gate.resolve(false)
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_CANCELLED'); scope.stop()
})
test('teardown disposes the compute owner and refuses new work', async () => {
  const scope = effectScope(), task = scope.run(() => useSheetRangeTask(() => 'data')), gate = deferred(), pending = task.run('边框', () => gate.promise)
  void task.compute; scope.stop(); gate.resolve('obsolete')
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_CANCELLED')
  await assert.rejects(() => task.run('后续', async () => true), error => error.code === 'COMPUTE_DISPOSED')
  assert.throws(() => task.compute, error => error.code === 'COMPUTE_DISPOSED')
})
test('paste routing counts the rectangular source/target combination rather than either separate area', () => {
  assert.equal(sheetPasteWorkArea({ startRow: 0, endRow: 999, startCol: 0, endCol: 0 }, 1, 1000), 1_000_000)
  assert.equal(sheetPasteWorkArea({ startRow: 2, endRow: 4, startCol: 1, endCol: 1 }, 2, 4), 12)
})
