import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createFormulaExpressionSession } from '../src/features/formula/formula-engine.ts'
import { FormulaCustomFunctionRegistry } from '../src/features/formula/formula-custom-functions.ts'
import { planSheetFunctionPreview, decodeSheetFunctionPreview, sheetFunctionPreviewText } from '../src/features/sheet-workbench/sheet-function-preview.ts'
import { encodeFormulaWorkbook, yieldFormulaHost } from '../src/compute/formula-workbook-codec.ts'
import { encodeFormulaValues } from '../src/compute/formula-value-buffer.ts'
import { calculateFormulaBatch } from '../src/compute/formula-batch.worker.ts'
import { readFormulaBatchOutput } from '../src/compute/formula-batch-tasks.ts'
import { cloneTask, validateTask, taskViews } from '../src/compute/tasks.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

// Drafts for unified validation. This uses the production expression evaluator
// and typed callback broker. Numeric WASM kernels are tested separately.
const budget = 256 * 1024 * 1024, check = () => {}
const loaded = { module: { compute_yield: yieldFormulaHost }, memory: new WebAssembly.Memory({ initial: 1 }) }
function workbook() {
  const model = createBlankWorkbook(); model.id = 'function-preview-book'
  model.sheets[0].id = 'function-preview-sheet'; model.sheets[0].rowCount = 200; model.sheets[0].columnCount = 26
  model.sheets[0].cells['0:0'] = createCell(0, 0, 7)
  model.sheets[0].cells['1:0'] = createCell(1, 0, 8)
  return model
}
function request(name, values, formula, whole = formula) {
  return { name, arguments: values.map((text, index) => ({ id: 'argument:' + index, text })), functionFormula: formula, formula: whole }
}
async function input(model, draft, descriptors = []) {
  const plan = planSheetFunctionPreview(draft)
  const snapshot = await encodeFormulaWorkbook(model, budget, check)
  const formulas = await encodeFormulaValues(plan.formulas, budget, check, yieldFormulaHost)
  const task = { kind: 'formulaBatch', snapshot, formulas, positions: new Uint32Array(plan.formulas.flatMap(() => [0, 4, 5])),
    params: { sourceCells: snapshot.values.length, previousCells: 0, expressionCount: plan.formulas.length, maxCalculatedCells: 4096,
      userId: 'local-user', now: Date.UTC(2026, 0, 1), randomSeed: 7, numberFormatLocale: 'en-US', customFunctions: descriptors,
      ...(plan.argumentPreview ? { argumentPreview: plan.argumentPreview } : {}) } }
  validateTask(task)
  return { plan, task }
}
async function preview(model, draft, registry) {
  const captured = registry?.capture(), host = captured?.createHost(model, { maxCalculatedCells: 4096 })
  const { plan, task } = await input(model, draft, captured ? [...captured.descriptors] : [])
  const result = await calculateFormulaBatch(loaded, task, createWasmTaskControl('formulaBatch', 'function-preview', model.id, 1), check, check,
    host ? packet => host.invoke(packet) : undefined)
  assert.ok(readFormulaBatchOutput(result.output, task))
  return { ...result, decoded: await decodeSheetFunctionPreview(result.output, plan, check), plan, task }
}

test('custom function preview observes the exact RAND arguments from its one authoritative callback', async () => {
  const model = workbook(), before = structuredClone(model), registry = new FormulaCustomFunctionRegistry()
  let calls = 0, invoked
  registry.register('PAIR_TOTAL', (left, right) => { calls++; invoked = [left, right]; return Number(left) + Number(right) })
  try {
    const result = await preview(model, request('PAIR_TOTAL', ['RAND()', 'RAND()'], '=PAIR_TOTAL(RAND(),RAND())'), registry)
    const values = [0, 1].map(index => result.decoded.arguments['argument:' + index].value)
    assert.deepEqual(values, invoked); assert.equal(calls, 1)
    assert.equal(result.decoded.functionResult.value, values[0] + values[1])
    assert.equal(result.decoded.functionResult, result.decoded.formulaResult)
    assert.equal(result.formulaFunctions.calls, 1); assert.deepEqual(model, before)
  } finally { registry.dispose() }
})

test('LET names and calculation previews retain the actual lexical scope and cell coordinates', async () => {
  const result = await preview(workbook(), request('LET', ['x', '7', 'x+ROW()'], '=LET(x,7,x+ROW())'))
  assert.deepEqual(result.decoded.arguments['argument:0'], { kind: 'binding', value: 'x', rows: 1, columns: 1, truncated: false })
  assert.equal(result.decoded.arguments['argument:1'].value, 7)
  assert.equal(result.decoded.arguments['argument:2'].value, 12)
  assert.equal(result.decoded.functionResult.value, 12)
  assert.equal(sheetFunctionPreviewText(result.decoded.arguments['argument:0']), '名称：x')
})

test('LAMBDA formal names are bindings and its uncalled body is explicitly unevaluated', async () => {
  const result = await preview(workbook(), request('LAMBDA', ['x', 'x+1'], '=LAMBDA(x,x+1)'))
  assert.equal(result.decoded.arguments['argument:0'].kind, 'binding')
  assert.equal(result.decoded.arguments['argument:0'].value, 'x')
  assert.deepEqual(result.decoded.arguments['argument:1'], { kind: 'unevaluated' })
  assert.equal(sheetFunctionPreviewText(result.decoded.arguments['argument:1']), '本次未求值')
})

test('unselected IF branches cannot invoke callbacks or acquire protected source reads for argument previews', async () => {
  const model = workbook(), registry = new FormulaCustomFunctionRegistry(); let calls = 0
  registry.register('PRIVATE_READ', () => { calls++; throw new Error('Unselected branch') })
  try {
    const result = await preview(model, request('IF', ['TRUE', 'A1', 'PRIVATE_READ(A2)'], '=IF(TRUE,A1,PRIVATE_READ(A2))'), registry)
    assert.deepEqual(result.decoded.functionResult.value, { kind: 'array', rows: 1, columns: 1, values: [7] }); assert.equal(calls, 0)
    assert.deepEqual(result.decoded.arguments['argument:2'], { kind: 'unevaluated' })
    const reads = [], observations = new Map()
    const session = createFormulaExpressionSession(model, { canReadRange: (_sheet, range) => {
      reads.push(range); return range.startRow !== 1
    } })
    assert.deepEqual(session.evaluateExpression('=IF(TRUE,A1,A2)', model.sheets[0].id, { row: 4, column: 5 }, 'if',
      false, { maxSampleCells: 4, onValue: (index, value) => observations.set(index, value) }), { kind: 'array', rows: 1, columns: 1, values: [7] })
    assert.equal(observations.has(2), false); assert.equal(reads.some(range => range.startRow === 1), false)
  } finally { registry.dispose() }
})

test('range argument samples carry complete dimensions and a bounded row-major value slice', async () => {
  const model = workbook()
  for (let row = 0; row < 100; row++) model.sheets[0].cells[row + ':0'] = createCell(row, 0, row + 1)
  const before = structuredClone(model), result = await preview(model, request('ROWS', ['A1:A100'], '=ROWS(A1:A100)'))
  const value = result.decoded.arguments['argument:0']
  assert.equal(result.decoded.functionResult.value, 100)
  assert.equal(value.rows, 100); assert.equal(value.columns, 1); assert.equal(value.truncated, true)
  assert.deepEqual(value.value, { kind: 'array', rows: 1, columns: 32, values: Array.from({ length: 32 }, (_, index) => index + 1) })
  assert.match(sheetFunctionPreviewText(value), /100 × 1/); assert.deepEqual(model, before)
})

test('incomplete calls preview supplied expressions and completed formula results keep distinct expression contexts', async () => {
  const incomplete = await preview(workbook(), { name: 'IF', arguments: [{ id: 'condition', text: 'A1>0' }, { id: 'empty', text: '' }] })
  assert.equal(incomplete.decoded.arguments.condition.value, true)
  assert.equal(incomplete.decoded.arguments.empty, undefined); assert.equal(incomplete.decoded.functionResult, undefined)
  const complete = await preview(workbook(), request('IF', ['TRUE', '7', '8'], '=IF(TRUE,7,8)', '=IF(TRUE,7,8)+1'))
  assert.equal(complete.decoded.functionResult.value, 7); assert.equal(complete.decoded.formulaResult.value, 8)
})

test('preview mappings are copied, require one real context and reject malformed output sampling', async () => {
  const { task, plan } = await input(workbook(), request('IF', ['TRUE', 'A1', 'A2'], '=IF(TRUE,A1,A2)'))
  const copied = cloneTask(task)
  task.params.argumentPreview.arguments[0].argument = 99
  assert.equal(copied.params.argumentPreview.arguments[0].argument, 0)
  assert.equal(taskViews(copied).length, 11); assert.equal(new Set(taskViews(copied).map(view => view.buffer)).size, 11)
  const mismatch = cloneTask(copied); mismatch.positions[4]++
  assert.throws(() => validateTask(mismatch), error => error.code === 'COMPUTE_INVALID_INPUT')
  const duplicate = cloneTask(copied); duplicate.params.argumentPreview.arguments[1].expression = duplicate.params.argumentPreview.arguments[0].expression
  assert.throws(() => validateTask(duplicate), error => error.code === 'COMPUTE_INVALID_INPUT')
  const calculated = await calculateFormulaBatch(loaded, copied, createWasmTaskControl('formulaBatch', 'preview-validation', workbook().id, 1), check, check)
  const malformed = { ...calculated.output, argumentPreview: calculated.output.argumentPreview.map(value => ({ ...value })) }
  malformed.argumentPreview[0].rows = 0; assert.equal(readFormulaBatchOutput(malformed, copied), null)
  const wrongState = { ...calculated.output, argumentPreview: calculated.output.argumentPreview.map(value => ({ ...value })) }
  wrongState.argumentPreview[0] = { kind: 'unevaluated' }
  await assert.rejects(decodeSheetFunctionPreview(wrongState, plan, check), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  const wrongShape = { ...calculated.output, argumentPreview: calculated.output.argumentPreview.map(value => ({ ...value })) }
  wrongShape.argumentPreview[1] = { kind: 'value', rows: 100, columns: 1, truncated: false }
  await assert.rejects(decodeSheetFunctionPreview(wrongShape, plan, check), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
})

test('invalid owner syntax never evaluates fallback argument expressions and ordinary batches remain unchanged', async () => {
  const invalid = await preview(workbook(), request('IF', ['TRUE', 'A1', 'A2'], '=IF('))
  assert.equal(invalid.decoded.functionResult.kind, 'invalid')
  assert.deepEqual(Object.values(invalid.decoded.arguments), [{ kind: 'invalid' }, { kind: 'invalid' }, { kind: 'invalid' }])
  const ordinary = await input(workbook(), { name: 'ordinary', arguments: [{ id: 'value', text: 'A1+1' }] })
  const result = await calculateFormulaBatch(loaded, ordinary.task, createWasmTaskControl('formulaBatch', 'ordinary', workbook().id, 1), check, check)
  assert.equal(result.output.argumentPreview, undefined)
  assert.equal((await decodeSheetFunctionPreview(result.output, ordinary.plan, check)).arguments.value.value, 8)
})
