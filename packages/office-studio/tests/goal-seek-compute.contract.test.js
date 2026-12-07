import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { GoalSeekGate } from '../src/compute/goal-seek-gate.ts'
import { readGoalSeekState } from '../src/compute/goal-seek-protocol.ts'
import { calculateGoalSeek } from '../src/compute/goal-seek.worker.ts'
import { encodeFormulaWorkbook, yieldFormulaHost } from '../src/compute/formula-workbook-codec.ts'
import { validateTask, cloneTask, estimateTaskMemory, transferTaskBuffers } from '../src/compute/tasks.ts'
import { readResult, progressUnits } from '../src/compute/guards.ts'
import { OfficeComputeClient } from '../src/compute/client.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { FormulaCustomFunctionRegistry } from '../src/features/formula/formula-custom-functions.ts'
import { runSheetGoalSeek, acceptSheetGoalSeek } from '../src/features/sheet-workbench/sheet-goal-seek-service.ts'

// Unrun drafts. Predetermined trial inputs test transport/evaluator composition;
// they do not replace numerical solving, which is covered by Rust and real WASM.
const budget = 256 * 1024 * 1024, check = () => {}
function model(formula = '=A1*2') {
  const book = createBlankWorkbook(); book.id = 'goal-book'; book.calculationMode = 'manual'
  book.sheets[0].id = 's'; book.sheets[0].cells = { '0:0': createCell(0, 0, 1), '0:1': { ...createCell(0, 1, 2), formula } }
  return book
}
const options = { formulaCell: { sheetId: 's', row: 0, column: 1 }, changingCell: { sheetId: 's', row: 0, column: 0 }, targetValue: 6, tolerance: 0.0001, maxIterations: 100 }
async function task(book = model()) {
  const snapshot = await encodeFormulaWorkbook(book, budget, check)
  return { kind: 'goalSeek', snapshot, options: structuredClone(options), params: { sourceCells: snapshot.values.length, previousCells: 0,
    maxCalculatedCells: 1000, userId: 'local-user', now: 0, randomSeed: 1 } }
}
function binding(context, target = 6, trials = [1, 3]) {
  const seen = [], stats = { freed: 0 }, boundary = { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
    controlDtoConversions: 1, jsonConversions: 0, rustBufferClones: 0 }
  let state = { status: 'running', nextValue: trials[0], changingValue: null, currentValue: null, iteration: 0, evaluations: 0 }
  const dto = () => { boundary.controlDtoConversions++; return { ...state } }
  const owner = { state: dto, observe: value => {
    seen.push(value); state.evaluations++
    if (!Number.isFinite(value)) state = { ...state, status: 'invalidValue', nextValue: null }
    else {
      state = { ...state, changingValue: state.nextValue, currentValue: value, iteration: state.iteration + 1 }
      state.status = Math.abs(value - target) < 0.0001 ? 'converged' : state.iteration >= trials.length ? 'iterationLimit' : 'running'
      state.nextValue = state.status === 'running' ? trials[state.iteration] : null
    }
    return dto()
  }, stop: () => { state = { ...state, status: 'stopped', nextValue: null }; return dto() },
  metadata: () => { boundary.controlDtoConversions++; return { context, transfer: { ...boundary } } }, free: () => stats.freed++ }
  return { seen, stats, loaded: { memory: new WebAssembly.Memory({ initial: 1 }), module: { create_goal_seek: () => owner, compute_yield: yieldFormulaHost } } }
}
test('trial values use the real evaluator without mutating the author snapshot; detached inputs still validate result metrics', async () => {
  const book = model(), before = structuredClone(book), input = await task(book), memory = estimateTaskMemory(input)
  validateTask(input); assert.deepEqual(progressUnits(input), { total: 100, unit: 'jobs' })
  const copy = cloneTask(input); copy.options.changingCell.row = 5; assert.equal(input.options.changingCell.row, 0)
  const context = createWasmTaskControl('goalSeek', 'goal', book.id, 0), fixture = binding(context), gate = new GoalSeekGate()
  const moved = structuredClone(input, { transfer: transferTaskBuffers(input) })
  const result = await calculateGoalSeek(fixture.loaded, moved, context, gate, check, check)
  assert.deepEqual(fixture.seen, [2, 6]); assert.deepEqual(book, before); assert.equal(fixture.stats.freed, 1)
  const message = { type: 'result', context, engineVersion: 'fixture', output: result.output, metrics: { elapsedMs: 1, ...memory,
    boundary: result.boundary, formulaFunctions: result.formulaFunctions, transport: { inputBytes: memory.inputBytes, inputTransfers: 6,
      outputBytes: 0, outputTransfers: 0, structuredResultMessages: 1 } } }
  assert.ok(readResult(message, { requestId: 'goal', documentId: book.id, modelRevision: 0 }, context, input, memory, 2))
  assert.equal(readGoalSeekState({ ...result.output.state, changingValue: Infinity }), null)
})
test('non numeric formulas terminate with an explicit state and release their owner', async () => {
  const input = await task(model('=1/0')), context = createWasmTaskControl('goalSeek', 'invalid', 'goal-book', 0), fixture = binding(context)
  const result = await calculateGoalSeek(fixture.loaded, input, context, new GoalSeekGate(), check, check)
  assert.equal(result.output.state.status, 'invalidValue'); assert.equal(result.output.formulaError, '#DIV/0!'); assert.equal(fixture.stats.freed, 1)
})
test('pause blocks without polling, step permits one iteration, and cancel wakes a paused owner', async () => {
  const gate = new GoalSeekGate(), state = { status: 'running', nextValue: 1, changingValue: null, currentValue: null, iteration: 0, evaluations: 0 }
  gate.update(state); gate.control('pause'); let passed = false
  const waiting = gate.checkpoint(state, check).then(() => { passed = true })
  await Promise.resolve(); assert.equal(passed, false)
  gate.control('step'); await waiting; assert.equal(gate.paused, false)
  const next = { ...state, iteration: 1, evaluations: 1 }; gate.update(next); assert.equal(gate.paused, true)
  let cancelled = false
  const pending = gate.checkpoint(next, () => { if (cancelled) throw new Error('cancelled') })
  cancelled = true; gate.dispose(); await assert.rejects(pending, /cancelled/)
})
test('stop during progress keeps the last evaluated pair and frees the Rust owner', async () => {
  const input = await task(), context = createWasmTaskControl('goalSeek', 'stop', 'goal-book', 0), fixture = binding(context), gate = new GoalSeekGate()
  const result = await calculateGoalSeek(fixture.loaded, input, context, gate, check, state => { if (state.iteration === 1) gate.control('stop') })
  assert.equal(result.output.state.status, 'stopped'); assert.equal(result.output.state.changingValue, 1)
  assert.deepEqual(fixture.seen, [2]); assert.equal(fixture.stats.freed, 1)
})
test('custom LAMBDA host reads the changing input from the same trial and discards earlier caches', async () => {
  const book = model('=APPLYFN(2,LAMBDA(v,v*A1))'), before = structuredClone(book), registry = new FormulaCustomFunctionRegistry()
  registry.register('APPLYFN', (value, lambda) => lambda.executeCustom(value).getValue())
  const custom = registry.capture(), context = createWasmTaskControl('goalSeek', 'lambda', book.id, 0), fixture = binding(context)
  const client = { memoryBudgetBytes: budget, submit: (input, runtime) => ({ cancel() {}, controlGoalSeek: () => false,
    promise: calculateGoalSeek(fixture.loaded, input, context, new GoalSeekGate(), check, check,
      packet => runtime.onFormulaFunction(packet, { signal: new AbortController().signal })) }) }
  try {
    const result = await runSheetGoalSeek(book, options, {}, { client, unitId: book.id, revision: 0, userId: 'local-user', locale: 'en-US',
      clock: { nowMs: 0, randomSeed: 1 }, custom, assertCurrent: check })
    assert.equal(result.state.status, 'converged'); assert.deepEqual(fixture.seen, [2, 6]); assert.deepEqual(book, before)
  } finally { registry.dispose() }
})
test('queued controls are sent after their own run, and stale handles cannot control the next job', async () => {
  const port = { onmessage: null, onerror: null, messages: [], postMessage(message, transfer = []) { this.messages.push(structuredClone(message, { transfer })) }, terminate() {} }
  const client = new OfficeComputeClient({ workerFactory: () => port, wasmModuleUrl: 'contract://goal-seek/module' })
  try {
    const job = client.submit(await task(), { documentId: 'goal-book', modelRevision: 0, ownership: 'transfer' })
    const cancelled = assert.rejects(job.promise, error => error.code === 'COMPUTE_CANCELLED')
    assert.equal(job.controlGoalSeek('pause'), true)
    port.onmessage({ data: { type: 'ready', protocolVersion: 2, engineVersion: 'fixture' } })
    assert.deepEqual(port.messages.map(message => message.type), ['init', 'run', 'goal-seek-control'])
    assert.equal(port.messages[2].context.requestId, job.requestId)
    job.cancel(); await cancelled; assert.equal(job.controlGoalSeek('resume'), false)
  } finally { client.dispose() }
})
test('cancel interrupts a pending acceptance callback and never treats elapsed time as acceptance', async () => {
  const controller = new AbortController(), output = { kind: 'goalSeek', state: { status: 'converged', changingValue: 3 }, kernelCount: 1 }
  const waiting = acceptSheetGoalSeek(output, { signal: controller.signal, accept: () => new Promise(() => {}) })
  controller.abort(); await assert.rejects(waiting)
  assert.equal(await acceptSheetGoalSeek({ ...output, state: { status: 'iterationLimit' } }, {}), false)
})
