import { readOfficePasswordOutput } from './office-password-protocol.ts'
import { readGoalSeekOutput, readGoalSeekState } from './goal-seek-protocol.ts'
import { readSolverOutput, readSolverState } from './solver-protocol.ts'
import { isRecord } from './protocol.ts'
import type { ComputeContext, ComputeMetrics, ComputeOutput, ComputeProgress, ComputeResult, ComputeTask, NumericStatistics } from './protocol.ts'
import { taskViews } from './tasks.ts'
import { isCompleteArrayBufferView, isUnsignedCount, isWasmTaskMetrics, matchesWasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import { readChartStatisticsOutput } from './chart-results.ts'
import { readSlicerMembersOutput } from './slicer-member-results.ts'
import { readCheckboxCellsOutput } from './checkbox-cell-results.ts'
import { readValidationListQueryOutput } from './validation-list-query-results.ts'
import { readFormulaNumericOutput } from './formula-numeric-results.ts'
import { formulaNumericLengths } from './formula-numeric-protocol.ts'
import { readFormulaRecalculationOutput } from './formula-recalculation-tasks.ts'
import { formulaWorkbookViews, formulaWorkbookByteLength } from './formula-workbook-protocol.ts'
import { documentTextOutputBytes, documentTextOutputViews, readDocumentBidiOutput, readDocumentShapingOutput } from './document-text-results.ts'
import { readFormulaBatchOutput } from './formula-batch-tasks.ts'
import { formulaValueBufferBytes, formulaValueBufferViews } from './formula-value-buffer.ts'
import type { FormulaCustomTransportMetrics } from './formula-custom-protocol.ts'
import { readSheetRangeOutput } from './sheet-range-tasks.ts'
import { sheetRangeOutputViews } from './sheet-range-protocol.ts'
import { pivotOutputViews } from './pivot-protocol.ts'
import { readPivotOutput } from './pivot-tasks.ts'
import { readDrawingMLEffectOutput } from './drawingml-effect-tasks'
import { readSparklineSamplesOutput } from './sparkline-samples-results'
import { sparklineSamplesOutputViews } from './sparkline-samples-protocol'
import { readTextToColumnsOutput } from './text-to-columns-protocol.ts'
import { readRemoveDuplicatesOutput } from './remove-duplicates-protocol.ts'

/** Callers may pass a private job owner; publish only the protocol identity. */
function publicComputeContext(context: ComputeContext): ComputeContext {
  return { requestId: context.requestId, documentId: context.documentId, modelRevision: context.modelRevision }
}

function isFiniteOrNull(value: unknown): value is number | null {
  return value === null || (typeof value === 'number' && Number.isFinite(value))
}
export function isNumericStatistics(value: unknown, length: number): value is NumericStatistics {
  if (!isRecord(value) || !isUnsignedCount(value.numericCount) || !isUnsignedCount(value.nonEmptyCount) || !isUnsignedCount(value.emptyCount)
    || !isUnsignedCount(value.errorCount) || !isUnsignedCount(value.invalidNumericCount) || typeof value.overflowed !== 'boolean') return false
  if (value.nonEmptyCount + value.emptyCount !== length
    || value.numericCount + value.errorCount + value.invalidNumericCount > value.nonEmptyCount) return false
  return ['sum', 'mean', 'min', 'max', 'populationVariance', 'sampleVariance', 'sampleStandardDeviation'].every((key) => isFiniteOrNull(value[key]))
}
function isMetrics(value: unknown, expected: Pick<ComputeMetrics, 'inputBytes' | 'estimatedPeakBytes'>): value is ComputeMetrics {
  return isWasmTaskMetrics(value) && isRecord(value) && value.inputBytes === expected.inputBytes
    && value.estimatedPeakBytes === expected.estimatedPeakBytes
}
export function progressUnits(task: ComputeTask): Pick<ComputeProgress, 'total' | 'unit'> {
  if (task.kind === 'officePassword') return { total: task.params.spinCount, unit: 'jobs' }
  if (task.kind === 'solver') return { total: 1_000_000, unit: 'jobs' }
  if (task.kind === 'goalSeek') return { total: task.options.maxIterations, unit: 'jobs' }
  if (task.kind === 'removeDuplicates') return { total: task.params.rowCount, unit: 'rows' }
  if (task.kind === 'textToColumns') return { total: task.params.textUnits + task.params.sourceRows, unit: 'values' }
  if (task.kind === 'sparklineSamples') return { total: task.params.series.reduce((sum, series) => sum + series.sourceCount, 0), unit: 'values' }
  if (task.kind === 'drawingmlEffects') return { total: task.params.width * task.params.height, unit: 'values' }
  if (task.kind === 'pivotReport') return { total: task.params.reports.length, unit: 'jobs' }
  if (task.kind === 'sheetRange') return { total: task.params.visitedCells, unit: 'cells' }
  if (task.kind === 'formulaBatch') return { total: task.params.expressionCount, unit: 'jobs' }
  if (task.kind === 'documentBidi') return { total: task.params.textUnits + task.params.paragraphCount, unit: 'values' }
  if (task.kind === 'documentShaping') return { total: task.params.segmentCount, unit: 'jobs' }
  if (task.kind === 'formulaRecalculation') return { total: task.params.sourceCells, unit: 'cells' }
  if (task.kind === 'formulaNumeric') return { total: 1, unit: 'jobs' }
  if (task.kind === 'validationListQuery') return { total: task.params.rowCount, unit: 'rows' }
  if (task.kind === 'checkboxCells') return { total: task.params.coveredCells, unit: 'cells' }
  if (task.kind === 'slicerMembers') return { total: task.params.rowCount, unit: 'rows' }
  if (task.kind === 'chartStatistics') return { total: task.params.jobs.length, unit: 'jobs' }
  if (task.kind === 'aggregate') return { total: task.values.length, unit: 'values' }
  if (task.kind === 'filter') return { total: task.rowCount, unit: 'rows' }
  return { total: task.rowCount < 2 ? 0 : task.rowCount * Math.ceil(Math.log2(task.rowCount)), unit: 'merge-writes' }
}
export function readProgress(data: Record<string, unknown>, context: ComputeContext, expected: Pick<ComputeProgress, 'total' | 'unit'>): ComputeProgress | null {
  context = publicComputeContext(context)
  if (data.type !== 'progress' || typeof data.ratio !== 'number' || !Number.isFinite(data.ratio) || data.ratio < 0 || data.ratio > 1
    || !isUnsignedCount(data.processed) || data.total !== expected.total || data.unit !== expected.unit
    || data.processed > expected.total || (data.phase !== 'initializing' && data.phase !== 'computing' && data.phase !== 'completed')) return null
  let formula: ComputeProgress['formula']
  if (data.formula !== undefined) {
    const value = data.formula
    if (!isRecord(value) || !['totalFormulasToCalculate', 'completedFormulasCount', 'totalArrayFormulasToCalculate',
      'completedArrayFormulasCount', 'formulaCycleIndex', 'stage'].every(key => isUnsignedCount(value[key]))
      || Number(value.stage) > 8 || Number(value.completedFormulasCount) > Number(value.totalFormulasToCalculate)
      || Number(value.completedArrayFormulasCount) > Number(value.totalArrayFormulasToCalculate)
      || Number(value.totalArrayFormulasToCalculate) > Number(value.totalFormulasToCalculate)) return null
    formula = { totalFormulasToCalculate: Number(value.totalFormulasToCalculate), completedFormulasCount: Number(value.completedFormulasCount),
      totalArrayFormulasToCalculate: Number(value.totalArrayFormulasToCalculate), completedArrayFormulasCount: Number(value.completedArrayFormulasCount),
      formulaCycleIndex: Number(value.formulaCycleIndex), stage: Number(value.stage) }
  }
  let goalSeek: ComputeProgress['goalSeek']
  let solver: ComputeProgress['solver']
  if (data.solver !== undefined) {
    const state = readSolverState(data.solver)
    if (!state || !isRecord(data.solver) || typeof data.solver.paused !== 'boolean' || data.processed !== state.iteration) return null
    solver = { ...state, paused: data.solver.paused }
  }
  if (data.goalSeek !== undefined) {
    const state = readGoalSeekState(data.goalSeek, expected.total)
    if (!state || !isRecord(data.goalSeek) || typeof data.goalSeek.paused !== 'boolean' || data.processed !== state.iteration) return null
    goalSeek = { ...state, paused: data.goalSeek.paused }
  }
  return { type: 'progress', ...context, phase: data.phase, ratio: data.ratio, processed: data.processed, ...expected, ...(formula ? { formula } : {}), ...(goalSeek ? { goalSeek } : {}), ...(solver ? { solver } : {}) }
}
function isFormulaFunctionMetrics(value: unknown): value is FormulaCustomTransportMetrics {
  return isRecord(value) && ['calls', 'inputBytes', 'outputBytes', 'inputTransfers', 'outputTransfers', 'stateCells'].every(key => isUnsignedCount(value[key]))
    && value.inputTransfers === Number(value.calls) * 5 && value.outputTransfers === Number(value.calls) * 4
}
export function readResult(data: Record<string, unknown>, context: ComputeContext, control: WasmTaskControl, task: ComputeTask,
  memory: Pick<ComputeMetrics, 'inputBytes' | 'estimatedPeakBytes'>, inputLength: number): ComputeResult | null {
  context = publicComputeContext(context)
  if (data.type !== 'result' || !matchesWasmTaskControl(data.context, control)
    || typeof data.engineVersion !== 'string' || !data.engineVersion.trim() || !isMetrics(data.metrics, memory)
    || !isRecord(data.output) || data.output.kind !== task.kind) return null
  const boundary = data.metrics.boundary
  const transport = data.metrics.transport
  if (task.kind === 'solver') {
    const output = readSolverOutput(data.output, task)
    if (!output || boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== taskViews(task).length
      || transport.outputBytes !== output.values.byteLength || transport.outputTransfers !== 1 || transport.structuredResultMessages !== 1
      || data.metrics.formulaFunctions !== undefined && !isFormulaFunctionMetrics(data.metrics.formulaFunctions)) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'goalSeek') {
    const output = readGoalSeekOutput(data.output, task)
    if (!output || boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0
      || boundary.controlDtoConversions < output.state.evaluations + 3 + (output.kernelCount - 1) * 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== taskViews(task).length
      || transport.outputBytes !== 0 || transport.outputTransfers !== 0 || transport.structuredResultMessages !== 1
      || data.metrics.formulaFunctions !== undefined && !isFormulaFunctionMetrics(data.metrics.formulaFunctions)) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'removeDuplicates') {
    const output = readRemoveDuplicatesOutput(data.output, task.params)
    if (!output) return null
    const bytes = output.indices.byteLength
    if (boundary.inputCopies !== Number(memory.inputBytes > 0) || boundary.inputBytes !== memory.inputBytes
      || boundary.outputCopies !== Number(bytes > 0) || boundary.outputBytes !== bytes || boundary.rustBufferClones !== 0
      || boundary.jsonConversions !== 0 || boundary.controlDtoConversions !== 2 || transport.inputBytes !== memory.inputBytes
      || transport.inputTransfers !== 1 || transport.outputBytes !== bytes || transport.outputTransfers !== 1 || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'officePassword') {
    const output = readOfficePasswordOutput(data.output, task.params)
    if (!output || boundary.inputCopies !== 1 || boundary.inputBytes !== memory.inputBytes || boundary.outputCopies !== 1 || boundary.outputBytes !== output.hash.byteLength
      || boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0 || boundary.controlDtoConversions !== 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== 1 || transport.outputBytes !== output.hash.byteLength
      || transport.outputTransfers !== 1 || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'textToColumns') {
    const output = readTextToColumnsOutput(data.output, task.params)
    if (!output) return null
    const bytes = output.text.byteLength + output.fields.byteLength + output.rows.byteLength
    // Empty text has no boundary copy. Offset/sentinel buffers still cross the
    // boundary, including when every parsed field is empty. Input views may
    // already be detached here, so their sizes come from the control DTO.
    const inputCopies = Number(task.params.textUnits > 0) + 1
    const outputCopies = Number(output.text.byteLength > 0) + 2
    if (boundary.inputCopies !== inputCopies || boundary.inputBytes !== memory.inputBytes || boundary.outputCopies !== outputCopies || boundary.outputBytes !== bytes
      || boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0 || boundary.controlDtoConversions !== 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== 2 || transport.outputBytes !== bytes
      || transport.outputTransfers !== 3 || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'sparklineSamples') {
    const output = readSparklineSamplesOutput(data.output, task.params)
    if (!output) return null
    const views = sparklineSamplesOutputViews(output), outputBytes = views.reduce((sum, view) => sum + view.byteLength, 0)
    const inputCopies = task.params.series.some(series => series.sourceCount > 0) ? 4 : 1
    const outputCopies = views.filter(view => view.byteLength > 0).length
    if (boundary.inputCopies !== inputCopies || boundary.inputBytes !== memory.inputBytes || boundary.outputCopies !== outputCopies || boundary.outputBytes !== outputBytes
      || boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0 || boundary.controlDtoConversions !== 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== 4 || transport.outputBytes !== outputBytes
      || transport.outputTransfers !== 5 || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'drawingmlEffects') {
    const output = readDrawingMLEffectOutput(data.output, task.params)
    if (!output || boundary.inputCopies !== 1 || boundary.inputBytes !== memory.inputBytes || boundary.outputCopies !== 1 || boundary.outputBytes !== output.pixels.byteLength
      || boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0 || boundary.controlDtoConversions !== 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== 1 || transport.outputBytes !== output.pixels.byteLength
      || transport.outputTransfers !== 1 || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'pivotReport') {
    const output = readPivotOutput(data.output, task)
    if (!output) return null
    const views = pivotOutputViews(output), outputBytes = views.reduce((bytes,view) => bytes+view.byteLength,0)
    if (boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0 || boundary.controlDtoConversions < output.kernelCount * 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== taskViews(task).length
      || transport.outputBytes !== outputBytes || transport.outputTransfers !== views.length || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'sheetRange') {
    const output = readSheetRangeOutput(data.output, task)
    if (!output) return null
    const views = sheetRangeOutputViews(output), outputBytes = views.reduce((bytes, view) => bytes + view.byteLength, 0)
    if (boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0 || boundary.controlDtoConversions !== output.kernelCount * 2
      || boundary.outputBytes !== output.visitedCells * 7 * 4 || boundary.inputCopies !== output.kernelCount * 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== taskViews(task).length
      || transport.outputTransfers !== views.length || transport.outputBytes !== outputBytes || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if ((task.kind === 'formulaBatch' || task.kind === 'formulaRecalculation')
    && data.metrics.formulaFunctions !== undefined && !isFormulaFunctionMetrics(data.metrics.formulaFunctions)) return null
  if (task.kind === 'formulaBatch') {
    const output = readFormulaBatchOutput(data.output, task)
    if (!output) return null
    const outputBytes = output.positions.byteLength + formulaValueBufferBytes(output.data)
    if (boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0 || boundary.controlDtoConversions !== output.kernelCount * 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== taskViews(task).length || transport.outputBytes !== outputBytes
      || transport.outputTransfers !== formulaValueBufferViews(output.data).length + 1 || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'documentBidi' || task.kind === 'documentShaping') {
    const output = task.kind === 'documentBidi' ? readDocumentBidiOutput(data.output, task.params) : readDocumentShapingOutput(data.output, task.params)
    if (!output) return null
    const outputViews = documentTextOutputViews(output), outputBytes = documentTextOutputBytes(output), inputs = taskViews(task)
    // Inputs belong to the Worker after dispatch; their main-thread views may
    // already be detached. Dimensions in the control DTO retain their values.
    const inputCopies = task.kind === 'documentBidi'
      ? Number(task.params.textUnits > 0) + 2 * Number(task.params.paragraphCount > 0)
      : Number(task.params.textUnits > 0) + Number(task.params.segmentCount > 0) + Number(task.params.fontBytesLength > 0)
    if (new Set(outputViews.map(view => view.buffer)).size !== outputViews.length
      || boundary.inputCopies !== inputCopies || boundary.inputBytes !== memory.inputBytes
      || boundary.outputCopies !== outputViews.filter(view => view.byteLength > 0).length || boundary.outputBytes !== outputBytes
      || boundary.controlDtoConversions !== 2 || boundary.jsonConversions !== 0 || boundary.rustBufferClones !== 0
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== inputs.length || transport.outputBytes !== outputBytes
      || transport.outputTransfers !== outputViews.length || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  if (task.kind === 'formulaRecalculation') {
    const output = readFormulaRecalculationOutput(data.output, task)
    if (!output) return null
    const outputBytes = formulaWorkbookByteLength(output.snapshot) + output.calculatedPositions.byteLength + output.detailsBytes.byteLength
    if (boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0 || boundary.controlDtoConversions !== output.kernelCount * 2
      || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== taskViews(task).length || transport.outputBytes !== outputBytes
      || transport.outputTransfers !== formulaWorkbookViews(output.snapshot).length + 2 || transport.structuredResultMessages !== 1) return null
    return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output, metrics: data.metrics }
  }
  const chartTask = task.kind === 'chartStatistics'
  const slicerTask = task.kind === 'slicerMembers'
  const checkboxTask = task.kind === 'checkboxCells'
  const listQueryTask = task.kind === 'validationListQuery'
  const formulaTask = task.kind === 'formulaNumeric'
  const formulaLengths = formulaTask ? formulaNumericLengths(task.params) : undefined
  const inputBytes = chartTask || slicerTask || checkboxTask || listQueryTask || formulaTask ? memory.inputBytes : inputLength * 9
  const inputCopies = formulaLengths ? Number(formulaLengths.left > 0) + Number(formulaLengths.right > 0)
    : listQueryTask ? 1 + (task.params.textByteLength ? 1 : 0) + (task.params.queryByteLength ? 1 : 0)
    : checkboxTask ? (task.params.rangeCount ? 1 : 0) + (task.params.mergeCount ? 1 : 0) + (task.params.existingCount ? 2 : 0)
    : slicerTask ? (task.params.rowCount ? 4 : 0) + 1
    + (task.params.textByteLength ? 1 : 0) + (task.params.dictionaryCount ? 1 : 0)
    : (inputLength ? 2 : 0) + (chartTask && task.params.rowCount ? 1 : 0)
  if (boundary.inputBytes !== inputBytes || boundary.inputCopies !== inputCopies
    || boundary.jsonConversions !== 0 || boundary.rustBufferClones !== 0
    || transport.inputBytes !== memory.inputBytes || transport.inputTransfers !== taskViews(task).length) return null
  let output: ComputeOutput
  let outputBytes = 0
  let outputCopies = 0
  let outputTransfers = 0
  let structuredResultMessages = 0
  if (data.output.kind === 'formulaNumeric') {
    if (task.kind !== 'formulaNumeric' || boundary.controlDtoConversions < 2) return null
    const numeric = readFormulaNumericOutput(data.output, task.params)
    if (!numeric) return null
    output = numeric; outputBytes = numeric.values.byteLength; outputCopies = Number(outputBytes > 0)
    outputTransfers = 1; structuredResultMessages = 1
  } else if (data.output.kind === 'validationListQuery') {
    if (task.kind !== 'validationListQuery' || boundary.controlDtoConversions < 2) return null
    const window = readValidationListQueryOutput(data.output, task.params)
    if (!window) return null
    output = window; outputBytes = window.indices.byteLength; outputCopies = outputBytes ? 1 : 0
    outputTransfers = 1; structuredResultMessages = 1
  } else if (data.output.kind === 'aggregate') {
    if (!isNumericStatistics(data.output.statistics, inputLength)) return null
    output = { kind: 'aggregate', statistics: data.output.statistics }
    structuredResultMessages = 1
  } else if (data.output.kind === 'checkboxCells') {
    if (task.kind !== 'checkboxCells' || boundary.controlDtoConversions < 2) return null
    const plan = readCheckboxCellsOutput(data.output, task.params)
    if (!plan) return null
    output = plan; outputBytes = plan.runs.byteLength; outputCopies = outputBytes ? 1 : 0; outputTransfers = 1; structuredResultMessages = 1
  } else if (data.output.kind === 'chartStatistics') {
    if (task.kind !== 'chartStatistics') return null
    const chart = readChartStatisticsOutput(data.output, task.params)
    if (!chart || boundary.controlDtoConversions < 2) return null
    output = chart
    outputBytes = chart.values.byteLength + chart.indices.byteLength
    outputCopies = (chart.values.byteLength ? 1 : 0) + (chart.indices.byteLength ? 1 : 0)
    outputTransfers = 2
    structuredResultMessages = 1
  } else if (data.output.kind === 'slicerMembers') {
    if (task.kind !== 'slicerMembers' || boundary.controlDtoConversions < 2) return null
    const members = readSlicerMembersOutput(data.output, task.params)
    if (!members) return null
    output = members
    outputBytes = members.indices.byteLength + members.hasData.byteLength
    outputCopies = (members.indices.byteLength ? 1 : 0) + (members.hasData.byteLength ? 1 : 0)
    outputTransfers = 2
    structuredResultMessages = 1
  } else {
    const indices = data.output.indices
    if ((data.output.kind !== 'sort' && data.output.kind !== 'filter') || task.kind === 'aggregate' || !(indices instanceof Uint32Array)
      || !isCompleteArrayBufferView(indices)
      || (task.kind !== 'sort' && task.kind !== 'filter')
      || (task.kind === 'sort' ? indices.length !== task.rowCount : indices.length > task.rowCount)) return null
    // Correctness and range membership are tested in the Rust kernel. The main
    // thread validates ownership and dimensions without rescanning all indices.
    output = { kind: data.output.kind, indices }
    outputBytes = indices.byteLength
    outputCopies = outputBytes ? 1 : 0
    outputTransfers = 1
  }
  if (boundary.outputBytes !== outputBytes || boundary.outputCopies !== outputCopies
    || transport.outputBytes !== outputBytes || transport.outputTransfers !== outputTransfers
    || transport.structuredResultMessages !== structuredResultMessages) return null
  return { type: 'result', ...context, context: control, engineVersion: data.engineVersion, output,
    metrics: { elapsedMs: data.metrics.elapsedMs, inputBytes: memory.inputBytes, estimatedPeakBytes: memory.estimatedPeakBytes,
      boundary, transport } }
}
