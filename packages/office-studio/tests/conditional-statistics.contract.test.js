import assert from 'node:assert/strict'
import { test } from 'vitest'
import { prepareConditionalFormatStatistics } from '../src/features/conditional-formatting/conditional-format-statistics.ts'
import { conditionalFormatStyleAt, createConditionalFormatStyleResolver } from '../src/features/conditional-formatting/conditional-formatting.ts'

const ranges = [{ startRow: 0, endRow: 100_000, startCol: 0, endCol: 0 }]
const rule = (type, fields = {}) => ({ id: type, type, ranges, priority: 1, style: { fill: '#aabbcc' },
  operator: 'greaterThan', formula1: '', ...fields })
const sheetOf = (values, rules) => ({ id: 'sheet', name: 'Sheet', cells: Object.fromEntries(values.map((rawValue, index) => [`A${index + 1}`, { rawValue }])), conditionalFormats: rules })
const emptyMetrics = { elapsedMs: 1, inputBytes: 0, estimatedPeakBytes: 0 }
function options(extra = {}) {
  const calls = []
  return { calls, documentId: 'book', modelRevision: 7, signal: new AbortController().signal,
    assertCurrent() {}, canViewCell: () => true, yieldTask: async () => {},
    compute: () => ({ submit(task, context) {
      // A protocol fixture supplies sorted output; Rust's sorter has its own
      // contracts. This checks feature packing, ownership and publication.
      calls.push({ task, context, values: [...task.left] })
      assert.equal(context.ownership, 'transfer')
      return { promise: Promise.resolve({ documentId: context.documentId, modelRevision: context.modelRevision,
        output: { kind: 'formulaNumeric', status: 0, values: Float64Array.from([...task.left].sort((a, b) => a - b)) }, metrics: emptyMetrics }) }
    } }), ...extra }
}

test('prepared summaries preserve rank ties, duplicate scalar keys, means and visual thresholds', async () => {
  const values = [1, 2, 2, 4, 9, 'ALPHA', 'alpha', '', null, true, Infinity]
  const rules = [rule('top10', { value: 40, isPercent: true }), rule('top10', { id: 'bottom', isBottom: true, value: 3 }),
    rule('average'), rule('duplicateValues'), rule('uniqueValues'), rule('dataBar'),
    rule('colorScale', { config: { thresholds: [{ value: { type: 'min' }, color: '#000000' },
      { value: { type: 'percentile', value: 60 }, color: '#888888' }, { value: { type: 'max' }, color: '#ffffff' }] } })]
  const source = sheetOf(values, rules), context = options(), batch = await prepareConditionalFormatStatistics(source, context)
  assert.equal(context.calls.length, 1, 'identical ranges share a single sort')
  assert.deepEqual(context.calls[0].values, [1, 2, 2, 4, 9])
  for (const item of rules) {
    const read = createConditionalFormatStyleResolver([item], () => { throw new Error('paint scanned the source') }, batch.read)
    const positioned = values.map((value, row) => ({ row, column: 0, value }))
    for (const [row, value] of values.entries()) assert.deepEqual(read(row, 0, value), conditionalFormatStyleAt([item], row, 0, value, [], positioned))
    assert.equal(batch.read(item).numeric.length, 0)
    assert.equal(batch.read(item).scoped.length, 0)
  }
  assert.equal(batch.metrics.packedBytes, 40)
  assert.equal(batch.metrics.scannedCells, values.length * 2)
})

test('large duplicate scopes do not rescan cells as visible cells or scroll frames change', async () => {
  const item = rule('duplicateValues'), values = Array.from({ length: 50_000 }, (_, index) => index % 7)
  const context = options(), batch = await prepareConditionalFormatStatistics(sheetOf(values, [item]), context)
  assert.equal(batch.metrics.scannedCells, values.length)
  assert.equal(context.calls.length, 0)
  for (let frame = 0; frame < 3; frame++) {
    const at = createConditionalFormatStyleResolver([item], () => { throw new Error('paint rescanned') }, batch.read)
    for (let row = frame * 200; row < (frame + 1) * 200; row++) assert.equal(at(row, 0, row % 7).fill, '#aabbcc')
  }
  assert.equal(batch.read(item).counts.size, 7)
})

test('overlapping ranges count each visible cell once and unreadable values never reach the Worker', async () => {
  const item = rule('top10', { value: 1, ranges: [ranges[0], { startRow: 0, endRow: 3, startCol: 0, endCol: 0 }] })
  const context = options({ canViewCell: row => row !== 2 }), batch = await prepareConditionalFormatStatistics(sheetOf([1, 5, 999, 4], [item]), context)
  assert.deepEqual(context.calls[0].values, [1, 5, 4])
  assert.equal(batch.read(item).numericCount, 3)
  assert.equal(batch.read(item).rankBoundary, 5)
})

test('explicit thresholds and empty numerical scopes never submit a zero-row sort', async () => {
  const explicit = rule('dataBar', { config: { min: { type: 'num', value: 0 }, max: { type: 'num', value: 10 } } })
  const sheet = sheetOf([], [explicit]), context = options()
  Object.defineProperty(sheet, 'cells', { get() { throw new Error('unneeded source scan') } })
  const batch = await prepareConditionalFormatStatistics(sheet, context)
  assert.equal(batch.read(explicit), undefined)
  const top = rule('top10'), empty = await prepareConditionalFormatStatistics(sheetOf(['text', null], [top]), context)
  assert.equal(empty.read(top).numericCount, 0)
  assert.equal(context.calls.length, 0)
})

test('source preparation yields and rejects cancellation, revision and ACL changes before publication', async () => {
  const source = sheetOf(Array.from({ length: 5000 }, (_, index) => index), [rule('average')])
  const controller = new AbortController(); let yields = 0
  await assert.rejects(prepareConditionalFormatStatistics(source, options({ signal: controller.signal,
    yieldTask: async () => { if (++yields === 3) controller.abort() } })), error => error.code === 'COMPUTE_CANCELLED')
  for (const change of ['revision', 'permission']) {
    let current = true
    await assert.rejects(prepareConditionalFormatStatistics(sheetOf([1, 2], [rule('top10')]), options({
      assertCurrent() { if (!current) throw new Error(`stale ${change}`) },
      compute: () => ({ submit() { current = false; return { promise: Promise.resolve({}) } } }),
    })), new RegExp(`stale ${change}`))
  }
})

test('memory and Worker errors reject preparation without synchronous painting fallback', async () => {
  await assert.rejects(prepareConditionalFormatStatistics(sheetOf(['a'.repeat(3000)], [rule('duplicateValues')]),
    options({ memoryBudgetBytes: 1024 })), error => error.code === 'COMPUTE_MEMORY_LIMIT')
  await assert.rejects(prepareConditionalFormatStatistics(sheetOf([1, 2], [rule('top10')]), options({
    compute: () => ({ submit() { return { promise: Promise.reject(new Error('worker unavailable')) } } }),
  })), /worker unavailable/)
  const at = createConditionalFormatStyleResolver([rule('top10')], () => { throw new Error('blocking fallback') }, () => undefined)
  assert.deepEqual(at(0, 0, 1), {})
})
