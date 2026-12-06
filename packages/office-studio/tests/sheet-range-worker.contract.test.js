import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { encodeFormulaWorkbook, decodeFormulaWorkbook } from '../src/compute/formula-workbook-codec.ts'
import { calculateSheetRange } from '../src/compute/sheet-range.worker.ts'
import { validateSheetRangeTask, estimateSheetRangeMemory, readSheetRangeDetails, readSheetRangeOutput } from '../src/compute/sheet-range-tasks.ts'
import { sheetRangeTaskViews, sheetRangeOutputViews, sheetFormatPainterSourceViews } from '../src/compute/sheet-range-protocol.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { createSheetAutoFillPlan } from '../src/features/sheet-workbench/sheet-auto-fill.ts'
import { createSheetClipboardPastePlan, applySheetClipboardPastePlan, captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { clipboardCellsWorkbook } from '../src/compute/sheet-range-codec.ts'
import { createChartDefinition } from '../src/features/charts/chart-engine.ts'
import { applySheetBorderFormatCommand } from '../src/features/sheet-workbench/sheet-border-format-command.ts'
import { applySheetFontFormatCommand } from '../src/features/sheet-workbench/sheet-font-format-command.ts'
import { applySheetLayoutFormatCommand } from '../src/features/sheet-workbench/sheet-layout-format-command.ts'
import { applySheetNumberFormatCommand } from '../src/features/sheet-workbench/sheet-number-format-command.ts'
import { applySheetTextToNumberCommand } from '../src/features/sheet-workbench/sheet-text-to-number-command.ts'
import { encodeSheetNumberFormatCells, decodeSheetNumberFormatCells } from '../src/compute/sheet-number-format-cells-codec.ts'
import { encodeSheetFormatPainterSource, decodeSheetFormatPainterSource } from '../src/compute/sheet-format-painter-source-codec.ts'
import { applySheetFormatPainterCommand, captureSheetFormatPainterSource } from '../src/features/sheet-workbench/sheet-format-painter.ts'
import { sheetRangeLimit, withSheetRangeWorkerExecution } from '../src/features/sheet-workbench/sheet-range-execution.ts'
import { sheetRangeWasmFixture, deferred } from './fixtures/sheet-range-compute.js'

// Drafts for unified validation. These do not substitute for real WASM/browser acceptance.
const budget = 512 * 1024 * 1024, idle = async () => {}, range = (r, c, er = r, ec = c) => ({ startRow: r, startCol: c, endRow: er, endCol: ec })
function workbook() {
  const book = createBlankWorkbook(); book.id = 'range-worker-book'; book.calculationMode = 'manual'
  book.sheets[0].id = 'data'; book.sheets[0].name = 'Data'; book.activeSheetId = 'data'
  delete book.sheets[0].rowCount; delete book.sheets[0].columnCount
  book.sheets[0].cells['0:0'] = createCell(0, 0, 1); book.sheets[0].cells['1:0'] = createCell(1, 0, 2)
  return book
}
async function task(book, request, clipboard, extra = {}) {
  const snapshot = await encodeFormulaWorkbook(book, budget, () => {}, idle)
  const result = { kind: 'sheetRange', snapshot, params: { sourceCells: snapshot.values.length, maxNewCells: 200_000, visitedCells: 200_000,
    userId: 'local-user', nowMs: 1_700_000_000_000, randomSeed: 3, request, ...extra } }
  if (clipboard) {
    const { cells, ...control } = clipboard
    result.clipboard = await encodeFormulaWorkbook(clipboardCellsWorkbook(clipboard), budget, () => {}, idle)
    result.clipboardControl = new TextEncoder().encode(JSON.stringify(control))
  }
  return result
}
async function run(input, loaded = sheetRangeWasmFixture(), check = () => {}, progress = () => {}) {
  validateSheetRangeTask(input)
  const context = createWasmTaskControl('sheetRange', 'draft-worker', 'range-worker-book', 3,
    { maxInputBytes: budget, maxOutputBytes: budget, maxWorkingBytes: budget })
  const result = await calculateSheetRange(loaded, input, context, check, progress)
  assert.ok(readSheetRangeOutput(result.output, input)); return result
}
async function painterTask(book, source, ranges, mergeConfirmed) {
  const input = await task(book, { operation: 'formatPainter', sheetId: 'data', ranges, ...(mergeConfirmed === undefined ? {} : { mergeConfirmed }) })
  input.formatPainterSource = await encodeSheetFormatPainterSource(source, budget, () => {})
  return input
}

test('range Worker materializes detached chart data and accepts the exact comparison base for optional paste', async () => {
  const source = workbook(), destination = workbook()
  source.id = 'copy-source'; source.sheets[0].defaultColumnWidth = 100; source.sheets[0].defaultRowHeight = 25
  const data = createBlankSheet('Backing'); data.id = 'backing'
  data.cells['0:0'] = createCell(0, 0, 'Label'); data.cells['0:1'] = createCell(0, 1, 'Value')
  data.cells['1:0'] = createCell(1, 0, 'A')
  data.cells['1:1'] = { ...createCell(1, 1, 19), formula: '=B3*2+1', dataType: 'formula', cachedDataType: 'number' }
  data.cells['2:1'] = createCell(2, 1, 9)
  source.sheets.push(data)
  source.charts = [createChartDefinition(source, 'data', { type: 'line',
    source: { sheetId: data.id, range: range(0, 0, 1, 1), orientation: 'columns' },
    categoryField: 0, valueFields: [1], position: { x: 75, y: 30 }, size: { width: 160, height: 120 } }, 'draft-chart')]
  const location = { unitId: source.id, sheetId: 'data', range: range(0, 0, 12, 6) }
  const clipboard = captureSheetClipboard(source, location)
  const target = { unitId: destination.id, sheetId: 'data', range: range(20, 2) }
  const fullRequest = { operation: 'paste', target, mode: 'all', sourceHistoryGeneration: 1, validateRestoration: false }
  const first = await run(await task(destination, fullRequest, clipboard))
  const pasted = await decodeFormulaWorkbook(first.output.snapshot, budget, () => {}, idle)
  const helper = pasted.sheets.find(sheet => sheet.id === pasted.charts[0].source.sheetId)
  assert.equal(helper.cells['1:1'].value, 19)
  assert.equal(helper.cells['1:1'].formula, '=B3*2+1')
  assert.equal(helper.cells['2:1'].value, 9)
  assert.equal(helper.metadata.officeClipboardObjectData, clipboard.id)
  const input = await task(destination, { ...fullRequest, mode: 'values', validateRestoration: true }, clipboard)
  input.comparison = await encodeFormulaWorkbook(pasted, budget, () => {}, idle)
  const second = await run(input)
  const replaced = await decodeFormulaWorkbook(second.output.snapshot, budget, () => {}, idle)
  assert.equal(replaced.sheets.length, 1)
  assert.equal(replaced.charts?.length ?? 0, 0)
  assert.equal(replaced.sheets[0].cells['20:2'].value, 1)
  pasted.sheets[1].metadata.officeClipboardObjectData = 'foreign-clipboard'
  input.comparison = await encodeFormulaWorkbook(pasted, budget, () => {}, idle)
  await assert.rejects(run(input), /非本次粘贴/)
})

test('cross workbook worker returns two owned candidates, accounts for source buffers and rejects missing or aliased output', async () => {
  const source = workbook(), target = workbook()
  source.id = 'source-book'; source.name = 'source.xlsx'; target.name = 'target.xlsx'; target.sheets[0].cells = {}
  const location = { unitId: source.id, sheetId: 'data', range: range(0, 0, 1, 0) }
  const clipboard = captureSheetClipboard(source, location, { copyType: 'cut', historyGeneration: 2 })
  const input = await task(target, { operation: 'crossCut', target: { unitId: target.id, sheetId: 'data', range: range(3, 2) },
    sourceUnitId: source.id, sourceRevision: 5, sourceHistoryGeneration: 2 }, clipboard, { maxNewCells: 2, visitedCells: 2 })
  input.cutSource = await encodeFormulaWorkbook(source, budget, () => {}, idle)
  assert.equal(estimateSheetRangeMemory(input).inputBytes, sheetRangeTaskViews(input).reduce((sum, view) => sum + view.byteLength, 0))
  const before = JSON.stringify([source, target]), result = await run(input)
  assert.equal(JSON.stringify([source, target]), before)
  const afterSource = await decodeFormulaWorkbook(result.output.cutSource, budget, () => {}, idle)
  const afterTarget = await decodeFormulaWorkbook(result.output.snapshot, budget, () => {}, idle)
  assert.equal(afterSource.sheets[0].cells['0:0'], undefined)
  assert.equal(afterTarget.sheets[0].cells['3:2'].value, 1)
  assert.equal(afterTarget.sheets[0].cells['4:2'].value, 2)
  assert.equal(new Set(result.buffers).size, result.buffers.length)
  assert.deepEqual(result.buffers, sheetRangeOutputViews(result.output).map(view => view.buffer))
  assert.equal(readSheetRangeOutput({ ...result.output, cutSource: undefined }, input), null)
  assert.equal(readSheetRangeOutput({ ...result.output, cutSource: result.output.snapshot }, input), null)
  assert.equal(readSheetRangeOutput({ ...result.output, envelopeJsonConversions: result.output.envelopeJsonConversions - 2 }, input), null)
  assert.throws(() => validateSheetRangeTask({ ...input, cutSource: undefined }), /源快照/)
})

test('format painter sources retain sparse inherited styles and deduplicate typed style payloads', async () => {
  const book = workbook(), sheet = book.sheets[0]
  sheet.columnStyles = { '0': { font: { family: 'Inherited', size: 17 }, fill: '#ff0000' } }
  setSheetCellStyleProperties(sheet.cells['0:0'], { font: { bold: true } }); setSheetCellStyleProperties(sheet.cells['1:0'], { font: { bold: true } })
  const source = captureSheetFormatPainterSource(sheet, range(0, 0, 1), 'local-user', book)
  const bytes = await encodeSheetFormatPainterSource(source, budget, () => {}), decoded = await decodeSheetFormatPainterSource(bytes, () => {}, idle)
  assert.deepEqual(JSON.parse(JSON.stringify(decoded)), JSON.parse(JSON.stringify(source)))
  assert.equal(bytes.styleOffsets.length, 2); assert.deepEqual([...bytes.styleIndices], [0, 0])
  assert.equal(bytes.styleCount, 1)
  assert.equal(new Set(sheetFormatPainterSourceViews(bytes).map(view => view.buffer)).size, 6)
})

test('format painter output remains verifiable after real transferable input buffers detach', async () => {
  const book = workbook(), sheet = book.sheets[0]
  setSheetCellStyleProperties(sheet.cells['0:0'], { fill: '#ff0000' })
  const input = await painterTask(book, captureSheetFormatPainterSource(sheet, range(0, 0)), [range(5, 1)])
  const transferred = structuredClone(input, { transfer: sheetRangeTaskViews(input).map(view => view.buffer) })
  assert.equal(input.formatPainterSource.styleOffsets.length, 0)
  assert.equal(input.formatPainterSource.styleCount, 1)
  const result = await run(transferred)
  assert.ok(readSheetRangeOutput(result.output, input))
  const candidate = await decodeFormulaWorkbook(result.output.snapshot, () => {}, idle)
  assert.equal(candidate.sheets[0].cells['5:1'].style.fill, '#ff0000')
})

test('format painter above the synchronous limit retains source tiling, destination values and one complete candidate', async () => {
  const book = workbook(), sheet = book.sheets[0]
  setSheetCellStyleProperties(sheet.cells['0:0'], { fill: '#ff0000' }); setSheetCellStyleProperties(sheet.cells['1:0'], { fill: '#00ff00' })
  sheet.cells['5:1'] = createCell(5, 1, 'destination')
  sheet.cells['6:1'] = createCell(6, 1, null); sheet.cells['6:1'].formula = '=A1+1'
  const source = captureSheetFormatPainterSource(sheet, range(0, 0, 1)), ranges = [range(5, 1, 100_005)], before = JSON.stringify(book)
  assert.throws(() => applySheetFormatPainterCommand(cloneModel(sheet), source, ranges), /同步处理/)
  const input = await painterTask(book, source, ranges), loaded = sheetRangeWasmFixture(), progress = []
  const { output } = await run(input, loaded, () => {}, value => progress.push(value)), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.equal(candidate.sheets[0].cells['5:1'].value, 'destination'); assert.equal(candidate.sheets[0].cells['6:1'].formula, '=A1+1')
  assert.equal(candidate.sheets[0].cells['100005:1'].style.fill, '#ff0000'); assert.equal(candidate.sheets[0].cells['100004:1'].style.fill, '#00ff00')
  assert.equal(JSON.stringify(book), before); assert.ok(loaded.calls[0].batches > 90); assert.ok(loaded.calls.every(call => call.freed))
  assert.ok(progress.every((value, index) => index === 0 || value >= progress[index - 1])); assert.equal(progress.at(-1), 1)
})

test('overlapping painter targets preserve the last source phase and the canonical small author model', async () => {
  const book = workbook(), sheet = book.sheets[0]
  setSheetCellStyleProperties(sheet.cells['0:0'], { fill: '#ff0000' }); setSheetCellStyleProperties(sheet.cells['1:0'], { fill: '#00ff00' })
  sheet.cells['5:1'] = createCell(5, 1, 'ab'); sheet.cells['5:1'].richText = [{ text: 'a', font: { name: 'Old' } }, { text: 'b', bold: true }]
  const source = captureSheetFormatPainterSource(sheet, range(0, 0, 1)), ranges = [range(5, 1, 9), range(6, 1, 10)], expected = cloneModel(book)
  applySheetFormatPainterCommand(expected.sheets[0], source, ranges, { styleContext: expected })
  const { output } = await run(await painterTask(book, source, ranges))
  assert.deepEqual(JSON.parse(JSON.stringify(await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle))), JSON.parse(JSON.stringify(expected)))
  assert.equal(expected.sheets[0].cells['6:1'].style.fill, '#ff0000')
})

test('large merge painting previews without changing cells and only confirmed painting relocates and clears donors', async () => {
  const book = workbook(), sheet = book.sheets[0]
  sheet.mergedRanges = [range(0, 0, 1)]; setSheetCellStyleProperties(sheet.cells['0:0'], { fill: '#ff0000' })
  sheet.cells['10:1'] = createCell(10, 1, 'keep'); sheet.cells['11:1'] = createCell(11, 1, 'drop')
  sheet.cells['100011:1'] = createCell(100_011, 1, 'last donor')
  const source = captureSheetFormatPainterSource(sheet, range(0, 0)), ranges = [range(10, 1, 100_011)], before = JSON.stringify(book)
  const preview = await run(await painterTask(book, source, ranges)), details = readSheetRangeDetails(preview.output.detailsBytes, { operation: 'formatPainter', sheetId: 'data', ranges })
  assert.equal(details.formatPainter.result.requiresConfirmation, true); assert.equal(details.formatPainter.result.discardedContentCount, 1)
  assert.deepEqual(JSON.parse(JSON.stringify(await decodeFormulaWorkbook(preview.output.snapshot, budget, () => {}, idle))), JSON.parse(before))
  const { output } = await run(await painterTask(book, source, ranges, true)), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.equal(candidate.sheets[0].cells['10:1'].value, 'keep'); assert.equal(candidate.sheets[0].cells['11:1'].value, null)
  assert.equal(candidate.sheets[0].cells['100010:1'].value, 'last donor'); assert.equal(candidate.sheets[0].cells['100011:1'].value, null)
  assert.equal(candidate.sheets[0].mergedRanges.length, 50_002); assert.equal(JSON.stringify(book), before)
})

test('a complete conditional source paints a large rectangle without creating blank author cells', async () => {
  const book = workbook(), sheet = book.sheets[0]
  sheet.conditionalFormats = [{ id: 'source-rule', type: 'expression', operator: 'greaterThan', formula1: '=A1>0', priority: 1,
    stopIfTrue: false, style: { fill: '#00ff00' }, ranges: [range(0, 0)] }]
  const source = captureSheetFormatPainterSource(sheet, range(0, 0)), ranges = [range(5, 1, 100_005)], input = await painterTask(book, source, ranges)
  const { output } = await run(input), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.equal(output.snapshot.values.length, 2); assert.equal(candidate.sheets[0].conditionalFormats.length, 1)
  assert.deepEqual(candidate.sheets[0].conditionalFormats[0].ranges, [range(0, 0), ranges[0]])
  assert.equal(readSheetRangeDetails(output.detailsBytes, input.params.request).formatPainter.result.changed, true)
})

test('format painter cancellation releases every Rust cursor and never changes its source author model', async () => {
  const book = workbook(); setSheetCellStyleProperties(book.sheets[0].cells['0:0'], { fill: '#ff0000' })
  const before = JSON.stringify(book), input = await painterTask(book, captureSheetFormatPainterSource(book.sheets[0], range(0, 0)), [range(5, 1, 100_005)])
  let cancelled = false
  const loaded = sheetRangeWasmFixture({ async yieldWorker() { if (loaded.calls.length) cancelled = true } })
  await assert.rejects(() => run(input, loaded, () => { if (cancelled) throw Object.assign(new Error('cancelled'), { code: 'COMPUTE_CANCELLED' }) }), error => error.code === 'COMPUTE_CANCELLED')
  assert.equal(JSON.stringify(book), before); assert.ok(loaded.calls.length > 0); assert.ok(loaded.calls.every(call => call.freed))
})

test('painter transport rejects missing sources, duplicate coordinates, invalid dictionaries and buffer aliases', async () => {
  const book = workbook(); setSheetCellStyleProperties(book.sheets[0].cells['0:0'], { fill: '#ff0000' })
  const source = captureSheetFormatPainterSource(book.sheets[0], range(0, 0, 1)), input = await painterTask(book, source, [range(5, 1)])
  assert.throws(() => validateSheetRangeTask({ ...input, formatPainterSource: undefined }))
  assert.throws(() => validateSheetRangeTask({ ...input, params: { ...input.params, request: { ...input.params.request, source } } }))
  assert.throws(() => validateSheetRangeTask({ ...input, formatPainterSource: { ...input.formatPainterSource, styleOffsets: Uint32Array.of(0, input.formatPainterSource.styleBytes.length + 1) } }))
  assert.throws(() => validateSheetRangeTask({ ...input, formatPainterSource: { ...input.formatPainterSource, rows: Uint32Array.of(0, 0), columns: Uint32Array.of(0, 0), styleIndices: Uint32Array.of(0, 0) } }))
  assert.throws(() => validateSheetRangeTask({ ...input, formatPainterSource: { ...input.formatPainterSource, columns: input.formatPainterSource.rows } }))
})

test('fill above the synchronous budget runs in batches with one complete detached candidate', async () => {
  const book = workbook(), before = JSON.stringify(book), source = range(0, 0, 1), selection = range(0, 0, 100_000)
  assert.throws(() => createSheetAutoFillPlan(book, 'data', source, selection, { applyType: 'SERIES' }), /同步预算/)
  const input = await task(book, { operation: 'fill', sheetId: 'data', source, selection, applyType: 'SERIES' }), loaded = sheetRangeWasmFixture(), progress = []
  const { output } = await run(input, loaded, () => {}, ratio => progress.push(ratio)), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.equal(candidate.sheets[0].cells['100000:0'].value, 100_001)
  assert.equal(Object.keys(candidate.sheets[0].cells).length, 100_001); assert.equal(JSON.stringify(book), before)
  assert.equal(loaded.calls.length, 1); assert.ok(loaded.calls[0].batches > 90); assert.equal(loaded.calls[0].freed, true)
  assert.ok(progress.every((value, index) => index === 0 || value >= progress[index - 1])); assert.equal(progress.at(-1), 1)
})

test('filtered series and relative formulas preserve the small canonical fill model', async () => {
  const book = workbook(); book.sheets[0].autoFilter = { range: range(0, 0, 6), columns: [], filteredRows: [3] }
  book.sheets[0].cells['0:1'] = createCell(0, 1, null); book.sheets[0].cells['0:1'].formula = '=A1+$D$1'
  const request = { operation: 'fill', sheetId: 'data', source: range(0, 1), selection: range(0, 1, 6), applyType: 'COPY' }
  const expected = createSheetAutoFillPlan(book, 'data', request.source, request.selection, { applyType: 'COPY', userId: 'local-user' })
  const { output } = await run(await task(book, request)), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.deepEqual(JSON.parse(JSON.stringify(candidate.sheets[0])), JSON.parse(JSON.stringify(expected.sheet)))
  assert.equal(candidate.sheets[0].cells['3:1'], undefined); assert.equal(candidate.sheets[0].cells['6:1'].formula, '=A7+$D$1')
})

test('copy and paste use the same author resource and formula semantics as the canonical planner', async () => {
  const book = workbook(), target = { unitId: book.id, sheetId: 'data', range: range(0, 0, 1) }
  const captured = captureSheetClipboard(book, target, { id: 'draft-copy', userId: 'local-user', revision: 3, historyGeneration: 1 })
  const copied = await run(await task(book, { operation: 'copy', target, id: 'draft-copy', copyType: 'copy', formulaOnly: false, historyGeneration: 1 }))
  const details = readSheetRangeDetails(copied.output.detailsBytes, { operation: 'copy', target, id: 'draft-copy', copyType: 'copy', formulaOnly: false, historyGeneration: 1 })
  assert.equal(details.copy.plain, '1\r\n2'); assert.deepEqual(details.copy.envelope.rows, [0, 1])
  const pasteTarget = { ...target, range: range(2, 1, 5, 1) }, plan = createSheetClipboardPastePlan(book, pasteTarget, captured, 'all', { userId: 'local-user', sourceHistoryGeneration: 1 })
  const expected = cloneModel(book); applySheetClipboardPastePlan(expected, plan)
  const result = await run(await task(book, { operation: 'paste', target: pasteTarget, mode: 'all', sourceHistoryGeneration: 1 }, captured))
  assert.deepEqual(JSON.parse(JSON.stringify(await decodeFormulaWorkbook(result.output.snapshot, budget, () => {}, idle))), JSON.parse(JSON.stringify(expected)))
})

test('inherited border clearing returns changed neighboring permission ranges with the canonical author model', async () => {
  const book = workbook(), sheet = book.sheets[0]; sheet.columnStyles = { '0': { border: { right: { style: 'thin', color: '#ff0000' } } } }
  const action = { apply: true, state: { type: 'none', style: 'thin', color: '#000000', active: true } }, ranges = [range(1, 0, 2)]
  const expected = cloneModel(book); applySheetBorderFormatCommand(expected.sheets[0], ranges, action, 'local-user', expected)
  const input = await task(book, { operation: 'border', sheetId: 'data', ranges, action }), { output } = await run(input)
  assert.deepEqual(JSON.parse(JSON.stringify((await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)).sheets[0])), JSON.parse(JSON.stringify(expected.sheets[0])))
  const details = readSheetRangeDetails(output.detailsBytes, input.params.request)
  assert.equal(details.border.changed, true); assert.ok(details.border.affectedRanges.length > 0)
})

test('external quoted TSV is parsed in the Worker and returns geometry consistent with its preparation estimate', async () => {
  const book = workbook(), request = { operation: 'paste', target: { unitId: book.id, sheetId: 'data', range: range(2, 2) }, mode: 'all', sourceHistoryGeneration: 1, textSize: { rows: 2, columns: 2 } }
  const input = await task(book, request); input.clipboardText = new TextEncoder().encode('"first\nline"\t"quote""value"\r\nlast\t4')
  const { output } = await run(input), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.equal(candidate.sheets[0].cells['2:2'].value, 'first\nline'); assert.equal(candidate.sheets[0].cells['2:3'].value, 'quote"value')
  assert.equal(candidate.sheets[0].cells['3:3'].value, 4); assert.ok(output.clipboard)
})

test('task control rejects unknown fields, inconsistent text geometry and aliased TypedArrays', async () => {
  const input = await task(workbook(), { operation: 'fill', sheetId: 'data', source: range(0, 0), selection: range(0, 0, 5) })
  assert.throws(() => validateSheetRangeTask({ ...input, extra: true }))
  assert.throws(() => validateSheetRangeTask({ ...input, params: { ...input.params, request: { ...input.params.request, extra: true } } }))
  const shared = new ArrayBuffer(input.snapshot.values.byteLength)
  assert.throws(() => validateSheetRangeTask({ ...input, snapshot: { ...input.snapshot, values: new Float64Array(shared), states: new Uint8Array(shared, 0, input.snapshot.states.length) } }))
  const text = { ...input, params: { ...input.params, maxNewCells: 1, request: { operation: 'paste', target: { unitId: 'range-worker-book', sheetId: 'data', range: range(0, 0) }, mode: 'all', sourceHistoryGeneration: 1, textSize: { rows: 2, columns: 2 } } }, clipboardText: new Uint8Array([1]) }
  assert.throws(() => validateSheetRangeTask(text)); assert.equal(sheetRangeTaskViews(input).length, 6)
  assert.ok(estimateSheetRangeMemory(input).estimatedPeakBytes > input.snapshot.positions.byteLength)
})

test('restoration paste requires an independent comparison snapshot', async () => {
  const book = workbook(), clipboard = captureSheetClipboard(book, { unitId: book.id, sheetId: 'data', range: range(0, 0) }, { historyGeneration: 1 })
  const input = await task(book, { operation: 'paste', target: { unitId: book.id, sheetId: 'data', range: range(2, 1) }, mode: 'values', sourceHistoryGeneration: 1, validateRestoration: true }, clipboard)
  assert.throws(() => validateSheetRangeTask(input))
  input.comparison = await encodeFormulaWorkbook(book, budget, () => {}, idle); assert.doesNotThrow(() => validateSheetRangeTask(input))
  input.comparison = input.snapshot; assert.throws(() => validateSheetRangeTask(input))
})

test('corrupt Rust source ordinals fail before publication and release the cursor', async () => {
  const input = await task(workbook(), { operation: 'fill', sheetId: 'data', source: range(0, 0, 1), selection: range(0, 0, 5), applyType: 'SERIES' })
  const loaded = sheetRangeWasmFixture({ corruptBatch(batch) { if (batch.length) batch[6] += 1 } })
  await assert.rejects(() => run(input, loaded), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  assert.equal(loaded.calls[0].freed, true); assert.equal(sheetRangeLimit(100_000), 100_000)
})

test('cancellation while yielding leaves the input model unchanged and clears the private execution scope', async () => {
  const book = workbook(), before = JSON.stringify(book), input = await task(book, { operation: 'fill', sheetId: 'data', source: range(0, 0), selection: range(0, 0, 3000), applyType: 'COPY' })
  let cancelled = false, yields = 0
  const loaded = sheetRangeWasmFixture({ async yieldWorker() { if (++yields > 4) cancelled = true } })
  await assert.rejects(() => run(input, loaded, () => { if (cancelled) throw Object.assign(new Error('cancelled'), { code: 'COMPUTE_CANCELLED' }) }), error => error.code === 'COMPUTE_CANCELLED')
  assert.equal(JSON.stringify(book), before); assert.ok(loaded.calls.every(call => call.freed)); assert.equal(sheetRangeLimit(100_000), 100_000)
})

test('execution scope refuses reentry and returns synchronous bounds after a rejected action', async () => {
  const gate = deferred(), owner = { maxCells: 1_000_000, maxEntries: 1000, maxBytes: budget, positions() { return [] } }
  const pending = withSheetRangeWorkerExecution(owner, () => gate.promise)
  await assert.rejects(() => withSheetRangeWorkerExecution(owner, async () => {}), error => error.code === 'COMPUTE_NOT_READY')
  gate.reject(new Error('draft failure')); await assert.rejects(() => pending, /draft failure/)
  assert.equal(sheetRangeLimit(100_000), 100_000)
})

test('output validation rejects malformed details, unexpected clipboard output and shared output buffers', async () => {
  const input = await task(workbook(), { operation: 'fill', sheetId: 'data', source: range(0, 0), selection: range(0, 0, 4) }), { output } = await run(input)
  assert.equal(readSheetRangeOutput({ ...output, detailsBytes: new TextEncoder().encode('{"operation":"fill"}') }, input), null)
  assert.equal(readSheetRangeOutput({ ...output, clipboard: output.snapshot }, input), null)
  assert.equal(readSheetRangeOutput({ ...output, detailsBytes: new Uint8Array(output.snapshot.metadataBytes.buffer) }, input), null)
  const backing = new Uint8Array(output.detailsBytes.byteLength + 4)
  backing.set(output.detailsBytes, 2)
  assert.equal(readSheetRangeOutput({ ...output, detailsBytes: backing.subarray(2, backing.length - 2) }, input), null)
  const detached = output.detailsBytes.slice()
  structuredClone(detached.buffer, { transfer: [detached.buffer] })
  assert.equal(readSheetRangeOutput({ ...output, detailsBytes: detached }, input), null)
})

test('font formatting above the synchronous budget preserves inherited style and filtered authors', async () => {
  const book = workbook(), sheet = book.sheets[0]
  sheet.columnStyles = { '0': { font: { family: 'Inherited Family', size: 19, color: '#123456' }, fill: '#f0f0f0' } }
  sheet.autoFilter = { range: range(0, 0, 100_000), columns: [], filteredRows: [500] }
  const ranges = [range(0, 0, 100_000)], action = { kind: 'mark', field: 'bold', value: true }, before = JSON.stringify(book)
  assert.throws(() => applySheetFontFormatCommand(cloneModel(sheet), ranges, action, 'local-user', [500], undefined, book), /同步预算/)
  const input = await task(book, { operation: 'font', sheetId: 'data', ranges, action }), loaded = sheetRangeWasmFixture()
  const { output } = await run(input, loaded), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  const last = candidate.sheets[0].cells['100000:0']
  assert.equal(last.style.font.bold, true); assert.equal(last.style.font.family, 'Inherited Family'); assert.equal(last.style.font.color, '#123456')
  assert.equal(last.style.fill, '#f0f0f0'); assert.equal(candidate.sheets[0].cells['500:0'], undefined)
  assert.equal(Object.keys(candidate.sheets[0].cells).length, 100_000); assert.equal(JSON.stringify(book), before)
  assert.ok(loaded.calls.some(call => call.batches > 90)); assert.ok(loaded.calls.every(call => call.freed))
})

test('mixed rich text and overlapping selections toggle one mark value while filtered authors stay intact', async () => {
  const book = workbook(), sheet = book.sheets[0]
  sheet.cells['0:0'].value = 'ab'; sheet.cells['0:0'].richText = [{ text: 'a', font: { bold: false } }, { text: 'b', font: { bold: true } }]
  setSheetCellStyleProperties(sheet.cells['1:0'], { font: { bold: true } }); sheet.cells['2:0'] = createCell(2, 0, 'filtered'); setSheetCellStyleProperties(sheet.cells['2:0'], { font: { bold: false } })
  sheet.autoFilter = { range: range(0, 0, 3), columns: [], filteredRows: [2] }
  const ranges = [range(0, 0, 3), range(0, 0)], action = { kind: 'mark', field: 'bold' }, expected = cloneModel(book)
  applySheetFontFormatCommand(expected.sheets[0], ranges, action, 'local-user', [2], undefined, expected)
  const { output } = await run(await task(book, { operation: 'font', sheetId: 'data', ranges, action }))
  const candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.deepEqual(JSON.parse(JSON.stringify(candidate.sheets[0])), JSON.parse(JSON.stringify(expected.sheets[0])))
  assert.ok(candidate.sheets[0].cells['0:0'].richText.every(run => run.font.bold === true))
  assert.equal(candidate.sheets[0].cells['2:0'].style.font.bold, false); assert.equal(candidate.sheets[0].cells['3:0'].style.font.bold, true)
})

test('a full-sheet font reset visits stored authors without materializing blank cells', async () => {
  const book = workbook(), sheet = book.sheets[0], ranges = [range(0, 0, 1_048_575, 16_383)], action = { kind: 'color', field: 'color', value: null }
  sheet.columnStyles = { '0': { font: { color: '#123456' } } }
  setSheetCellStyleProperties(sheet.cells['0:0'], { font: { color: '#ff0000' } }); sheet.cells['0:0'].richText = [{ text: '1', font: { color: '#00ff00' } }]
  const expected = cloneModel(book); applySheetFontFormatCommand(expected.sheets[0], ranges, action, 'local-user', [], undefined, expected)
  const input = await task(book, { operation: 'font', sheetId: 'data', ranges, action }, undefined, { maxNewCells: 0, visitedCells: 4 })
  const { output } = await run(input), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.equal(Object.keys(candidate.sheets[0].cells).length, 2); assert.equal(output.visitedCells, 0)
  assert.deepEqual(JSON.parse(JSON.stringify(candidate.sheets[0])), JSON.parse(JSON.stringify(expected.sheets[0])))
  assert.equal(candidate.sheets[0].cells['0:0'].style.font.color, null)
  assert.equal(candidate.sheets[0].columnStyles['0'].font.color, '#123456')
})

test('layout toggles and primary-cell shrink use one shared wrap invariant across duplicate ranges', async () => {
  const book = workbook(), sheet = book.sheets[0], ranges = [range(0, 0, 3), range(0, 0)]
  setSheetCellStyleProperties(sheet.cells['0:0'], { shrinkToFit: true }); setSheetCellStyleProperties(sheet.cells['1:0'], { wrap: true }); setSheetCellStyleProperties(sheet.cells['1:0'], { wrapStrategy: 'wrap' })
  const action = { kind: 'toggle-wrap' }, expected = cloneModel(book)
  applySheetLayoutFormatCommand(expected.sheets[0], ranges, action, 'local-user', [], expected)
  const { output } = await run(await task(book, { operation: 'layout', sheetId: 'data', ranges, action }))
  const candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.deepEqual(JSON.parse(JSON.stringify(candidate.sheets[0])), JSON.parse(JSON.stringify(expected.sheets[0])))
  for (const cell of Object.values(candidate.sheets[0].cells)) { assert.equal(cell.style.wrapStrategy, 'wrap'); assert.equal(cell.style.shrinkToFit, false) }
  const shrink = { kind: 'shrink' }, primary = { row: 1, col: 0 }, request = { operation: 'layout', sheetId: 'data', ranges, action: shrink, primary }
  const final = await run(await task(candidate, request)), shrunk = await decodeFormulaWorkbook(final.output.snapshot, budget, () => {}, idle)
  for (const cell of Object.values(shrunk.sheets[0].cells)) { assert.equal(cell.style.shrinkToFit, true); assert.equal(cell.style.wrapStrategy, 'overflow') }
})

test('decimal formatting uses the global selection precision and preserves lossy scientific values', async () => {
  const book = workbook(), sheet = book.sheets[0], ranges = [range(0, 0, 2)], action = { kind: 'decimals', delta: 1 }
  sheet.cells['0:0'].value = 1.2; sheet.cells['1:0'].value = 2.345; sheet.cells['2:0'] = createCell(2, 0, 1e25)
  const expected = cloneModel(book); applySheetNumberFormatCommand(expected.sheets[0], ranges, action, 'en-US', false, 'local-user', expected)
  const { output } = await run(await task(book, { operation: 'numberFormat', sheetId: 'data', ranges, action }, undefined, { region: 'en-US' }))
  const candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.deepEqual(JSON.parse(JSON.stringify(candidate.sheets[0])), JSON.parse(JSON.stringify(expected.sheets[0])))
  assert.equal(candidate.sheets[0].cells['0:0'].style.numberFormat, '0.0000'); assert.equal(candidate.sheets[0].cells['1:0'].style.numberFormat, '0.0000')
  const second = await run(await task(book, { operation: 'numberFormat', sheetId: 'data', ranges, action: { kind: 'set', pattern: '0.00' } }))
  const guarded = await decodeFormulaWorkbook(second.output.snapshot, budget, () => {}, idle)
  assert.equal(guarded.sheets[0].cells['2:0'].style.numberFormat, 'General'); assert.equal(guarded.sheets[0].cells['2:0'].value, 1e25)
})

test('per-cell formats use paired coordinates, a deduplicated dictionary and last duplicate wins', async () => {
  const book = workbook(), values = [{ row: 0, col: 1, pattern: '0.00' }, { row: 10, col: 3, pattern: '0.00' }, { row: 0, col: 1, pattern: '0%' }]
  const formats = await encodeSheetNumberFormatCells(values, budget, () => {})
  assert.equal(formats.patternOffsets.length, 3); assert.deepEqual([...formats.patternIndices], [0, 0, 1])
  assert.deepEqual(await decodeSheetNumberFormatCells(formats, () => {}, idle), values)
  const input = await task(book, { operation: 'numberFormat', sheetId: 'data', ranges: [], action: { kind: 'cells' } }, undefined, { maxNewCells: values.length, visitedCells: values.length * 2 })
  input.numberFormatCells = formats
  const loaded = sheetRangeWasmFixture(), { output } = await run(input, loaded), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.equal(candidate.sheets[0].cells['0:1'].style.numberFormat, '0%'); assert.equal(candidate.sheets[0].cells['10:3'].style.numberFormat, '0.00')
  assert.equal(candidate.sheets[0].cells['10:1'], undefined); assert.equal(candidate.sheets[0].cells['0:3'], undefined)
  assert.ok(loaded.calls.every(call => call.params.paired === true && call.freed))
})

test('per-cell format contracts reject aliasing, invalid indices and unknown control fields', async () => {
  const input = await task(workbook(), { operation: 'numberFormat', sheetId: 'data', ranges: [], action: { kind: 'cells' } })
  input.numberFormatCells = await encodeSheetNumberFormatCells([{ row: 0, col: 1, pattern: '0.00' }], budget, () => {})
  for (const override of [{ columns: input.numberFormatCells.rows }, { patternIndices: Uint32Array.of(99) }, { patternOffsets: Uint32Array.of(0, 0) }, { extra: true }]) {
    assert.throws(() => validateSheetRangeTask({ ...input, numberFormatCells: { ...input.numberFormatCells, ...override } }))
  }
  assert.throws(() => validateSheetRangeTask({ ...input, params: { ...input.params, request: { ...input.params.request, ranges: [range(0, 0)] } } }))
  await assert.rejects(() => encodeSheetNumberFormatCells([{ row: 0, col: 1, pattern: '0.00' }], 8, () => {}), error => error.code === 'COMPUTE_MEMORY_LIMIT')
})

test('full-sheet text conversion handles zero, locale percentages and currency without creating blank authors', async () => {
  const book = workbook(), sheet = book.sheets[0], ranges = [range(0, 0, 1_048_575, 16_383)]
  for (const [row, value] of ['0', '12.5%', '$1,234.50', 'TRUE', '=1+2', ''].entries()) sheet.cells[`${row}:0`] = createCell(row, 0, value)
  sheet.cells['4:0'].formula = '=1+2'; sheet.columnStyles = { '0': { font: { color: '#123456' } } }
  setSheetCellStyleProperties(sheet.cells['0:0'], { numberFormat: '@' }); sheet.cells['0:0'].richText = [{ text: '0', font: { bold: true } }]
  sheet.cells['0:0'].metadata = { publicBody: { body: { dataStream: '0\r\n' } }, clipboardHtml: '<b>0</b>', retainedAuthor: 1 }
  const expected = cloneModel(book); applySheetTextToNumberCommand(expected.sheets[0], ranges, 'en-US', false, 'local-user', expected, 2023)
  const input = await task(book, { operation: 'textToNumber', sheetId: 'data', ranges }, undefined, { maxNewCells: 0, visitedCells: 12, region: 'en-US' })
  const loaded = sheetRangeWasmFixture(), { output } = await run(input, loaded), candidate = await decodeFormulaWorkbook(output.snapshot, budget, () => {}, idle)
  assert.deepEqual(JSON.parse(JSON.stringify(candidate.sheets[0])), JSON.parse(JSON.stringify(expected.sheets[0])))
  assert.deepEqual([0, 1, 2].map(row => candidate.sheets[0].cells[`${row}:0`].value), [0, 0.125, 1234.5])
  assert.equal(Object.keys(candidate.sheets[0].cells).length, 6); assert.equal(candidate.sheets[0].cells['0:0'].metadata.publicBody, undefined)
  assert.equal(candidate.sheets[0].cells['0:0'].metadata.retainedAuthor, 1); assert.equal(candidate.sheets[0].cells['0:0'].style.font.color, '#123456')
  assert.equal(candidate.sheets[0].cells['3:0'].value, 'TRUE'); assert.equal(candidate.sheets[0].cells['4:0'].formula, '=1+2')
  assert.equal(output.visitedCells, 6); assert.ok(loaded.calls.every(call => call.params.paired === true && call.freed))
})

test('text conversion control requires a zero materialization budget and a boolean result', async () => {
  const input = await task(workbook(), { operation: 'textToNumber', sheetId: 'data', ranges: [range(0, 0, 1)] }, undefined, { maxNewCells: 0 })
  assert.throws(() => validateSheetRangeTask({ ...input, params: { ...input.params, maxNewCells: 1 } }))
  assert.throws(() => validateSheetRangeTask({ ...input, params: { ...input.params, request: { ...input.params.request, action: {} } } }))
  const { output } = await run(input)
  assert.equal(readSheetRangeDetails(output.detailsBytes, input.params.request).textToNumber.changed, false)
  assert.equal(readSheetRangeOutput({ ...output, detailsBytes: new TextEncoder().encode(JSON.stringify({ operation: 'textToNumber', textToNumber: { changed: 1 } })) }, input), null)
})
