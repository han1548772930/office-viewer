import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { ConditionalFormatExpressions } from '../src/features/conditional-formatting/conditional-format-expressions.ts'
import { FormulaExpressionSource } from '../src/compute/formula-expression-source.ts'
import { createFormulaExpressionSession } from '../src/features/formula/formula-engine.ts'
import { sheetFormulaHostPolicy } from '../src/features/sheet-workbench/sheet-formula-policy.ts'
import { calculateFormulaBatch } from '../src/compute/formula-batch.worker.ts'
import { estimateFormulaBatchMemory } from '../src/compute/formula-batch-tasks.ts'
import { formulaValueBufferBytes } from '../src/compute/formula-value-buffer.ts'
import { decodeFormulaWorkbook, yieldFormulaHost } from '../src/compute/formula-workbook-codec.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetCellPaint } from '../src/rendering/spreadsheet/scene.ts'
import { conditionalViewportAreas } from '../src/rendering/spreadsheet/conditional-areas.ts'

// Drafts for unified validation. The protocol fixture runs the real Worker
// batch evaluator without browser transport or a replacement numeric kernel.
const loaded = { module: { compute_yield: yieldFormulaHost }, memory: new WebAssembly.Memory({ initial: 1 }) }
function sample() {
  const workbook = createBlankWorkbook(); workbook.id = 'conditional-book'
  const sheet = workbook.sheets[0]; sheet.name = 'Data'
  const other = createBlankSheet('Other'); other.cells['0:0'] = createCell(0, 0, 7); other.cells['1:0'] = createCell(1, 0, 9)
  workbook.sheets.push(other); workbook.metadata = { definedNames: [{ name: 'Threshold', refersTo: '=Other!$A$1' }] }
  return { workbook, sheet, other }
}
const area = rows => [{ rows, columns: [0] }]
const rule = (formula, id = 'condition') => ({ id, type: 'expression', formula1: formula, operator: '', priority: 1,
  ranges: [{ startRow: 0, endRow: 1_048_575, startCol: 0, endCol: 0 }], style: { fill: '#123456' } })
function options(extra = {}) {
  const calls = [], controller = new AbortController()
  return { calls, controller, documentId: 'conditional-book', modelRevision: 3, userId: 'local-user', signal: controller.signal,
    assertCurrent() {}, canViewCell: () => true,
    sourceFactory(workbook) { return { dispose() {}, async evaluate(expressions) {
      calls.push(expressions)
      const session = createFormulaExpressionSession(workbook, sheetFormulaHostPolicy('local-user'))
      return expressions.map(item => session.evaluateExpression(item.formula, workbook.sheets[item.sheetIndex].id, item, `${item.row}/${item.column}/${item.formula}`))
    } } }, ...extra }
}

test('conditional preparation uses real workbook names, relative cross-sheet refs and dynamic references', async () => {
  const { workbook, sheet } = sample(), rules = [rule('=Other!A1=Threshold'), rule('=INDIRECT("Other!A"&ROW())>8', 'dynamic')]
  const config = options(), cache = new ConditionalFormatExpressions(workbook, sheet.id, rules, config), before = JSON.stringify(workbook)
  await cache.prepare(area([0, 1]))
  assert.equal(cache.read(rules[0].formula1, rules[0], 0, 0), true)
  assert.equal(cache.read(rules[0].formula1, rules[0], 1, 0), false)
  assert.equal(cache.read(rules[1].formula1, rules[1], 0, 0), false)
  assert.equal(cache.read(rules[1].formula1, rules[1], 1, 0), true)
  await cache.prepare(area([0, 1])); assert.equal(config.calls.length, 1, 'scrolling back reuses the revision cache')
  await cache.prepare(area([1, 2])); assert.equal(config.calls[1].length, 2, 'only new coordinates are evaluated')
  assert.equal(JSON.stringify(workbook), before); cache.dispose()
})

test('conditional dynamic source permissions and revision cancellation prevent stale publication', async () => {
  const { workbook, sheet, other } = sample(), condition = rule('=INDIRECT("Other!A1")')
  other.rangeProtectionRules = [{ id: 'private', permissionId: 'private', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }],
    ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView' }]
  const config = options(), cache = new ConditionalFormatExpressions(workbook, sheet.id, [condition], config)
  await cache.prepare(area([0])); assert.deepEqual(cache.read(condition.formula1, condition, 0, 0), { kind: 'error', code: '#REF!' })
  config.controller.abort()
  assert.equal(cache.read(condition.formula1, condition, 0, 0), undefined)
  await assert.rejects(cache.prepare(area([1])), error => error.code === 'COMPUTE_CANCELLED'); cache.dispose()
})

test('formula cache is bounded and page snapshots survive later viewport eviction', async () => {
  const { workbook, sheet } = sample(), condition = rule('=ROW()'), config = options({ retainedBytes: 450 })
  const cache = new ConditionalFormatExpressions(workbook, sheet.id, [condition], config)
  await cache.prepare(area([0])); const snapshot = cache.snapshot(area([0]))
  for (let row = 1; row < 12; row++) await cache.prepare(area([row]))
  assert.ok(cache.retainedBytes <= 450)
  assert.equal(snapshot(condition.formula1, condition, 0, 0), 1)
  assert.throws(() => cache.assertReady(area([0])), error => error.code === 'COMPUTE_NOT_READY')
  await assert.rejects(cache.prepare(area([0, 1, 2, 3, 4])), error => error.code === 'COMPUTE_MEMORY_LIMIT'); cache.dispose()
})

test('Canvas consumes prepared rules without accessing hidden formula sources during painting', async () => {
  const { workbook, sheet } = sample(), condition = rule('=Other!A1=Threshold')
  sheet.conditionalFormats = [condition]
  const view = toExcelWorkbookView(workbook).sheets[0], geometry = new SpreadsheetGeometry(view)
  const viewport = { width: 240, height: 100, scrollLeft: 0, scrollTop: 0, zoom: 1 }
  const actualRule = view.conditionalFormats[0], config = options()
  const cache = new ConditionalFormatExpressions(workbook, sheet.id, view.conditionalFormats, config)
  await cache.prepare(conditionalViewportAreas(geometry, viewport))
  const count = config.calls.length
  const paint = createSpreadsheetCellPaint(geometry, viewport, { conditionalFormatFormulas: cache.read })
  assert.ok(paint.background.commands.some(command => command.fill === '#123456'))
  assert.equal(cache.read(actualRule.formula1, actualRule, 0, 0), true)
  assert.equal(config.calls.length, count); cache.dispose()
})

function transport() {
  const messages = []; let snapshot, workbook, terminated = false
  const port = { onmessage: null, onerror: null, onmessageerror: null, terminate() { terminated = true },
    postMessage(message, transfer) {
      const data = structuredClone(message, { transfer }); messages.push({ type: data.type, buffers: transfer.length })
      void (async () => {
        let result
        if (data.type === 'source') {
          snapshot = data.snapshot; workbook = await decodeFormulaWorkbook(snapshot, 256 * 1024 * 1024, () => {}, yieldFormulaHost)
          result = { type: 'ready', context: data.context }
        } else {
          const task = { kind: 'formulaBatch', snapshot, positions: data.positions, formulas: data.formulas, params: data.params }
          const calculated = await calculateFormulaBatch(loaded, task, data.context, () => {}, () => {}, undefined, { workbook, stored: true })
          const inputBytes = data.positions.byteLength + formulaValueBufferBytes(data.formulas)
          result = { type: 'result', context: data.context, output: calculated.output, wasmMemoryBytes: loaded.memory.buffer.byteLength, metrics: { elapsedMs: 0,
            inputBytes, estimatedPeakBytes: estimateFormulaBatchMemory(task).estimatedPeakBytes, boundary: calculated.boundary,
            transport: { inputBytes, inputTransfers: 5, outputBytes: calculated.buffers.reduce((sum, buffer) => sum + buffer.byteLength, 0),
              outputTransfers: calculated.buffers.length, structuredResultMessages: 1 } } }
        }
        if (!terminated) port.onmessage?.({ data: result })
      })().catch(error => port.onerror?.(error))
    } }
  return { port, messages, get terminated() { return terminated } }
}
test('retained formula Worker transfers workbook once and expressions for subsequent views', async () => {
  const { workbook } = sample(), link = transport(), controller = new AbortController()
  const source = new FormulaExpressionSource(workbook, { documentId: workbook.id, modelRevision: 3, userId: 'local-user',
    signal: controller.signal, assertCurrent() {}, workerFactory: () => link.port, wasmModuleUrl: 'fixture://compute' })
  assert.deepEqual(await source.evaluate([{ sheetIndex: 0, row: 0, column: 0, formula: '=Other!A1' }]), [7])
  assert.deepEqual(await source.evaluate([{ sheetIndex: 0, row: 1, column: 0, formula: '=Other!A2' }]), [9])
  assert.deepEqual(link.messages, [{ type: 'source', buffers: 6 }, { type: 'expressions', buffers: 5 }, { type: 'expressions', buffers: 5 }])
  assert.ok(source.metrics.sourceBytes > 0)
  controller.abort(); assert.equal(link.terminated, true)
  await assert.rejects(source.evaluate([]), error => error.code === 'COMPUTE_CANCELLED')
})
