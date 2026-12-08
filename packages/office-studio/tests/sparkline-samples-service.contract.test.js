import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { SparklineSamplesService } from '../src/features/sparkline/sparkline-samples-service.ts'
import { FormulaCustomFunctionRegistry } from '../src/features/formula/formula-custom-functions.ts'
import { estimateSparklineSamplesMemory } from '../src/compute/sparkline-samples-tasks.ts'
import { sparklineCellAddress } from '../src/features/sparkline/sparkline-reference.ts'

// This client is a protocol double for preparation contracts. Rust/browser tests validate the real sampler.
function preparedOutput(task) {
  const values = [], x = [], indices = [], flags = [], offsets = [0], summaries = []
  for (const [seriesIndex, series] of task.params.series.entries()) {
    const begin = task.offsets[seriesIndex], end = task.offsets[seriesIndex + 1], numbers = [], dates = []
    let sampleCount = 0, numericCount = 0
    for (let at = begin; at < end; at++) {
      const state = task.states[at]
      if (!series.containHiddenCells && state & 16 || series.dateAxis && !(state & 32)) continue
      sampleCount++
      if (series.dateAxis) dates.push(task.dates[at])
      if ((state & 3) === 1) { numbers.push(task.values[at]); numericCount++ }
      if (values.length - offsets[seriesIndex] < series.maxPoints) {
        values.push((state & 3) === 1 ? task.values[at] : 0); x.push(.5); indices.push(at - begin); flags.push((state & 3) === 1 ? 0 : 1)
      }
    }
    offsets.push(values.length)
    summaries.push({ sampleCount, numericCount, min: numbers.length ? Math.min(...numbers) : null, max: numbers.length ? Math.max(...numbers) : null,
      dateAxis: series.dateAxis, minDate: dates.length ? Math.min(...dates) : null, maxDate: dates.length ? Math.max(...dates) : null,
      pieTotal: numbers.reduce((sum, value) => sum + Math.abs(value), 0) })
  }
  return { kind: 'sparklineSamples', values: Float64Array.from(values), x: Float64Array.from(x), indices: Uint32Array.from(indices),
    flags: Uint8Array.from(flags), offsets: Uint32Array.from(offsets), summaries }
}
function client({ budget = 128 * 1024 * 1024, submitted } = {}) {
  const calls = []
  return { calls, memoryBudgetBytes: budget, setDocumentRevision() {}, submit(task, options) {
    calls.push({ task, options })
    const output = preparedOutput(task), memory = estimateSparklineSamplesMemory(task.params)
    return { promise: Promise.resolve().then(async () => {
      await submitted?.(task, options)
      return { documentId: options.documentId, modelRevision: options.modelRevision, output,
        metrics: { elapsedMs: 1, inputBytes: memory.inputBytes, estimatedPeakBytes: memory.estimatedPeakBytes,
          boundary: { inputCopies: 4, inputBytes: memory.inputBytes, outputCopies: 5, outputBytes: output.values.byteLength * 2 + output.indices.byteLength + output.flags.byteLength + output.offsets.byteLength,
            rustBufferClones: 0, controlDtoConversions: 2, jsonConversions: 0 },
          transport: { inputTransfers: 4, inputBytes: memory.inputBytes, outputTransfers: 5,
            outputBytes: output.values.byteLength * 2 + output.indices.byteLength + output.flags.byteLength + output.offsets.byteLength, structuredResultMessages: 1 } } }
    }) }
  } }
}
function workbook(values = [2, 4, 6], id = 'root') {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = id; model.name = `${id}.xlsx`; model.calculationMode = 'manual'; sheet.id = 'data'; sheet.name = 'Data'; model.activeSheetId = sheet.id
  sheet.cells = Object.fromEntries(values.map((value, column) => [`0:${column}`, createCell(0, column, value)]))
  return model
}
function context(model) {
  const view = toExcelWorkbookView(model)
  return { sheets: view.sheets, formulaWorkbook: model, metadata: model.metadata, tables: model.tables, userId: 'local-user' }
}
const spec = (sourceRange = 'A1:C1', targetRange = 'D1', patch) => ({ type: 'line', color: '#246fce', sourceRange, targetRange, ...patch })
const options = patch => ({ documentId: 'root', modelRevision: 3, assertCurrent() {}, ...patch })

test('manual formula cells use the author evaluator without publishing caches or model changes', async () => {
  const model = workbook([null, 2]), source = model.sheets[0].cells['0:0']
  Object.assign(source, { formula: '=B1*3', display: '999', cachedDataType: 'number' })
  const before = JSON.stringify(model), target = spec('A1'), transport = client()
  const batch = await new SparklineSamplesService(transport).prepare(context(model), 'data', [target], options())
  assert.deepEqual(batch.samples.get(target).samples, [6])
  assert.ok(batch.samples.get(target).sources.some(area => area.range.startCol === 1))
  assert.equal(JSON.stringify(model), before)
  assert.deepEqual([...transport.calls[0].task.values], [6])
})

test('new spill blanks and existing derived children read the same current anchor result', async () => {
  const model = workbook([null]), source = model.sheets[0].cells['0:0']
  source.formula = '=SEQUENCE(1,3,2,2)'
  const target = spec(), transport = client(), before = JSON.stringify(model)
  const batch = await new SparklineSamplesService(transport).prepare(context(model), 'data', [target], options())
  assert.deepEqual(batch.samples.get(target).samples, [2, 4, 6]); assert.equal(JSON.stringify(model), before)
  source.metadata = { formulaSpill: { version: 1, rows: 1, columns: 3 } }
  model.sheets[0].cells['0:1'] = { ...createCell(0, 1, 999), metadata: { formulaSpillOwner: {
    version: 1, sheetId: 'data', row: 0, column: 0, rowOffset: 0, columnOffset: 1 } } }
  const cached = await new SparklineSamplesService(client()).prepare(context(model), 'data', [target], options())
  assert.deepEqual(cached.samples.get(target).samples, [2, 4, 6])
})

test('invalid spill ownership and unavailable formula authority cannot expose their cached scalar', async () => {
  const model = workbook([null, 999]), target = spec('B1')
  model.sheets[0].cells['0:1'].metadata = { formulaSpillOwner: { version: 1, sheetId: 'data', row: 0, column: 0, rowOffset: 0, columnOffset: 1 } }
  const batch = await new SparklineSamplesService(client()).prepare(context(model), 'data', [target], options())
  assert.equal(batch.samples.get(target).sourceStatus, 'invalid'); assert.deepEqual(batch.samples.get(target).samples, [])
  const formula = workbook([null]); Object.assign(formula.sheets[0].cells['0:0'], { formula: '=1+1', display: '999', cachedDataType: 'number' })
  const view = toExcelWorkbookView(formula), missing = spec('A1')
  const unavailable = await new SparklineSamplesService(client()).prepare({ sheets: view.sheets }, 'data', [missing], options())
  assert.equal(unavailable.samples.get(missing).sourceStatus, 'unresolved')
  assert.equal(unavailable.samples.get(missing).diagnostic.reason, 'formula-authority-unavailable')
})

test('date sources become a separate typed input and their real length must match', async () => {
  const model = workbook([2, 4, 6, 100, 130, 110]), X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', XM = 'http://schemas.microsoft.com/office/excel/2006/main'
  const source = length => ({ version: 1, groupXml: `<x14:sparklineGroup xmlns:x14="${X14}" xmlns:xm="${XM}" dateAxis="1"><xm:f>D1:${length}</xm:f></x14:sparklineGroup>` })
  const target = spec('A1:C1', 'G1', { officeSource: source('F1') }), transport = client()
  const batch = await new SparklineSamplesService(transport).prepare(context(model), 'data', [target], options())
  assert.equal(batch.samples.get(target).dateAxis, true)
  assert.deepEqual([...transport.calls[0].task.dates], [100, 130, 110])
  assert.deepEqual([...transport.calls[0].task.states], [33, 33, 33])
  assert.ok(batch.samples.get(target).sources.some(area => area.range.startCol === 3 && area.range.endCol === 5))
  const mismatch = spec('A1:C1', 'G1', { officeSource: source('E1') })
  const invalid = await new SparklineSamplesService(client()).prepare(context(model), 'data', [mismatch], options())
  assert.equal(invalid.samples.get(mismatch).sourceStatus, 'invalid')
  await assert.rejects(new SparklineSamplesService(client()).prepare(context(model), 'data', [mismatch], options({ strictSources: true })))
})

test('normal preparation redacts individual denied or missing sources while strict preparation rejects', async () => {
  const model = workbook(), good = spec('A1'), denied = spec('B1'), missing = spec('NoSuchName')
  const policy = { canReadSource: (_sheet, range) => range.startCol !== 1 }
  const batch = await new SparklineSamplesService(client()).prepare(context(model), 'data', [good, denied, missing], options(policy))
  assert.equal(batch.samples.get(good).sourceStatus, 'ready'); assert.deepEqual(batch.samples.get(good).samples, [2])
  assert.equal(batch.samples.get(denied).sourceStatus, 'denied'); assert.equal(batch.samples.get(missing).sourceStatus, 'unresolved')
  assert.deepEqual(batch.samples.get(denied).samples, []); assert.deepEqual(batch.samples.get(missing).samples, [])
  await assert.rejects(new SparklineSamplesService(client()).prepare(context(model), 'data', [denied], options({ ...policy, strictSources: true })))
})

test('revocation after Worker completion rejects all derived output before publication', async () => {
  let allowed = true
  const transport = client({ submitted: () => { allowed = false } })
  await assert.rejects(new SparklineSamplesService(transport).prepare(context(workbook()), 'data', [spec('A1')],
    options({ canReadSource: () => allowed })), /无权读取/)
  assert.equal(transport.calls.length, 1)
})

test('more than 4096 series use sequential bounded tasks and complete shared group extrema', async () => {
  const model = workbook([]), sheet = model.sheets[0]
  for (let row = 0; row < 4097; row++) {
    sheet.cells[`${row}:0`] = createCell(row, 0, row + 1)
    const target = spec(sparklineCellAddress(row, 0), sparklineCellAddress(row, 1), {
      groupId: 'all', extremumMin: { type: 'group' }, extremumMax: { type: 'group' } })
    sheet.cells[`${row}:1`] = { ...createCell(row, 1, null), sparkline: target }
  }
  const sourceContext = context(model), targets = Object.values(sourceContext.sheets[0].cells).flatMap(cell => cell.sparkline ? [cell.sparkline] : [])
  const transport = client(), batch = await new SparklineSamplesService(transport).prepare(sourceContext, 'data', targets, options())
  assert.equal(transport.calls.length, 2); assert.deepEqual(transport.calls.map(call => call.task.params.series.length), [4096, 1])
  assert.equal(batch.samples.size, 4097); assert.deepEqual(batch.groups.get('data:all'), { min: 1, max: 4097 })
  assert.equal(batch.metrics.boundary.inputCopies, 8); assert.equal(batch.metrics.boundary.outputCopies, 10)
  assert.ok(batch.samples.get(targets[4096]).sources.some(area => area.range.startRow === 4096))
}, 20_000)

test('3D members and third loaded workbook name chains preserve explicit source units', async () => {
  const model = workbook([1]); model.sheets[0].name = 'One'
  for (const [name, value] of [['Two', 2], ['Three', 3]]) {
    const sheet = createBlankSheet(name); sheet.id = name.toLowerCase(); sheet.cells['0:0'] = createCell(0, 0, value); model.sheets.push(sheet)
  }
  const threeD = spec('One:Three!A1'), threeDBatch = await new SparklineSamplesService(client()).prepare(context(model), 'data', [threeD], options())
  assert.deepEqual(threeDBatch.samples.get(threeD).samples, [1, 2, 3])
  assert.deepEqual([...new Set(threeDBatch.samples.get(threeD).sources.map(area => area.sheet.id))].sort(), ['data', 'three', 'two'])
  const second = workbook([8], 'second'), third = workbook([17], 'third')
  second.metadata = { definedNames: [{ name: 'Trail', refersTo: "'[third.xlsx]Data'!$A$1" }] }
  const thirdContext = { ...context(third), unitId: 'third', aliases: ['third.xlsx'] }
  const secondContext = { ...context(second), unitId: 'second', aliases: ['second.xlsx'], externalWorkbooks: [thirdContext] }
  const root = { ...context(model), externalWorkbooks: [secondContext] }, target = spec("'[second.xlsx]Data'!Trail")
  const external = await new SparklineSamplesService(client()).prepare(root, 'data', [target], options())
  assert.deepEqual(external.samples.get(target).samples, [17])
  assert.ok(external.samples.get(target).sources.some(area => area.unitId === 'third'))
})

test('custom functions resume through their captured host and retain actual parameter reads', async () => {
  const registry = new FormulaCustomFunctionRegistry(), model = workbook([2]), target = spec('HOSTTREND(A1)')
  let calls = 0
  registry.registerAsync('HOSTTREND', async value => { calls++; return [[value * 2, value * 3]] })
  try {
    const before = JSON.stringify(model), root = { ...context(model), customFunctions: registry.capture() }
    const batch = await new SparklineSamplesService(client()).prepare(root, 'data', [target], options())
    assert.deepEqual(batch.samples.get(target).samples, [4, 6]); assert.equal(calls, 1)
    assert.ok(batch.samples.get(target).sources.some(area => area.range.startCol === 0)); assert.equal(JSON.stringify(model), before)
  } finally { registry.dispose() }
})

test('callback LAMBDA source ACL failures propagate instead of becoming a cached error scalar', async () => {
  const registry = new FormulaCustomFunctionRegistry(), model = workbook([2, 9]), target = spec('HOSTLAMBDA(LAMBDA(x,B1+x))')
  registry.register('HOSTLAMBDA', lambda => lambda.executeCustom(2).getValue())
  try {
    const root = { ...context(model), customFunctions: registry.capture() }, policy = options({ canReadSource: (_sheet, range) => range.startCol !== 1 })
    const batch = await new SparklineSamplesService(client()).prepare(root, 'data', [target], policy)
    assert.equal(batch.samples.get(target).sourceStatus, 'denied'); assert.deepEqual(batch.samples.get(target).samples, [])
  } finally { registry.dispose() }
})

async function heldCustom(action, settings) {
  const registry = new FormulaCustomFunctionRegistry(), controller = new AbortController(), model = workbook([2]), target = spec('HOLDTREND(A1)')
  let release, entered
  const started = new Promise(resolve => { entered = resolve })
  registry.registerAsync('HOLDTREND', () => { entered(); return new Promise(resolve => { release = resolve }) })
  const transport = client(), root = { ...context(model), customFunctions: registry.capture() }
  const pending = new SparklineSamplesService(transport).prepare(root, 'data', [target], options({ signal: controller.signal, ...settings }))
  try {
    await Promise.race([started, pending.then(() => { throw new Error('Sample preparation finished before the custom callback started.') })])
    await action({ registry, controller, pending, transport })
  } finally { release?.([[4]]); registry.dispose() }
}

test('cancelling a pending callback stops preparation without waiting for the callback to settle', async () => {
  await heldCustom(async ({ controller, pending, transport }) => {
    controller.abort(); await assert.rejects(pending, error => error.code === 'COMPUTE_CANCELLED'); assert.equal(transport.calls.length, 0)
  })
})

test('registration changes and deadlines reject pending callback results before sampling', async () => {
  await heldCustom(async ({ registry, pending, transport }) => {
    registry.register('REPLACEMENT', value => value)
    await assert.rejects(pending, error => error.code === 'COMPUTE_STALE_RESULT'); assert.equal(transport.calls.length, 0)
  })
  const timeoutMs = 100, clock = vi.spyOn(performance, 'now').mockReturnValue(0)
  try {
    await heldCustom(async ({ pending, transport }) => {
      clock.mockReturnValue(timeoutMs)
      await assert.rejects(pending, error => error.code === 'COMPUTE_TIMEOUT')
      assert.equal(transport.calls.length, 0)
    }, { timeoutMs })
  } finally { clock.mockRestore() }
})

test('formula sessions created during scalar filling are included in the final peak admission', async () => {
  const model = workbook([2])
  for (let row = 10; row < 510; row++) model.sheets[0].cells[`${row}:1`] = { ...createCell(row, 1, null), formula: '=1+1' }
  const memory = estimateSparklineSamplesMemory({ series: [{ sourceCount: 1, type: 'line', emptyCells: 'gap', nonNumericCells: 'gap',
    containHiddenCells: false, dateAxis: false, maxPoints: 2048 }] })
  const transport = client({ budget: memory.estimatedPeakBytes + 64 * 1024 })
  await assert.rejects(new SparklineSamplesService(transport).prepare(context(model), 'data', [spec('A1')], options()), error => error.code === 'COMPUTE_MEMORY_LIMIT')
  assert.equal(transport.calls.length, 0)
})
