import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { validateFormulaSnapshot } from './formula-workbook-codec.ts'
import { formulaWorkbookByteLength, formulaWorkbookViews, type FormulaRecalculationTask, type FormulaRecalculationOutput } from './formula-workbook-protocol.ts'

/** Object estimates are conservative budgets, not measured browser heap peaks. */
export function estimateFormulaRecalculationMemory(task: FormulaRecalculationTask) {
  const inputBytes = formulaWorkbookByteLength(task.snapshot) + (task.previous ? formulaWorkbookByteLength(task.previous) : 0)
  const sourceObjects = (task.params.sourceCells * 2 + task.params.previousCells) * 512
  const outputCells = task.params.sourceCells + task.params.maxCalculatedCells
  return { inputBytes, estimatedPeakBytes: inputBytes * 2 + sourceObjects + task.params.maxCalculatedCells * 512 + outputCells * 53 + 32 * 1024 * 1024 }
}
export function validateFormulaRecalculationTask(value: unknown): asserts value is FormulaRecalculationTask {
  if (!isRecord(value) || value.kind !== 'formulaRecalculation' || !isRecord(value.params)) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式重算任务无效')
  validateFormulaSnapshot(value.snapshot)
  if (value.previous !== undefined) validateFormulaSnapshot(value.previous)
  const params = value.params
  for (const key of ['sourceCells', 'previousCells', 'maxCalculatedCells']) if (!Number.isSafeInteger(params[key]) || Number(params[key]) < 0 || Number(params[key]) > 16_000_000) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '公式源或派生单元格预算无效')
  }
  if (value.snapshot.values.length !== params.sourceCells || (value.previous?.values.length ?? 0) !== params.previousCells
    || typeof params.userId !== 'string' || !params.userId.trim() || params.userId.length > 4096
    || typeof params.now !== 'number' || !Number.isFinite(params.now) || !Number.isFinite(new Date(params.now).getTime())
    || !Number.isSafeInteger(params.randomSeed) || Number(params.randomSeed) < 0 || Number(params.randomSeed) > 0xffff_ffff
    || params.numberFormatLocale !== undefined && (typeof params.numberFormatLocale !== 'string' || params.numberFormatLocale.length > 128)
    || params.initialCalculation !== undefined && params.initialCalculation !== 'forced' && params.initialCalculation !== 'whenEmpty'
    || Object.keys(params).some(key => !['sourceCells', 'previousCells', 'maxCalculatedCells', 'userId', 'now', 'randomSeed', 'numberFormatLocale', 'customFunctions', 'initialCalculation'].includes(key))) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '公式上下文、时钟或快照计数无效')
  }
  if (params.customFunctions !== undefined) {
    if (!Array.isArray(params.customFunctions) || params.customFunctions.length > 4096) throw new ComputeError('COMPUTE_INVALID_INPUT', '自定义公式目录无效')
    const names = new Set<string>(), ids = new Set<number>()
    for (const descriptor of params.customFunctions) {
      if (!isRecord(descriptor) || typeof descriptor.name !== 'string' || !descriptor.name || descriptor.name.length > 255
        || descriptor.name !== descriptor.name.toUpperCase() || !Number.isSafeInteger(descriptor.id) || Number(descriptor.id) < 1
        || typeof descriptor.asynchronous !== 'boolean' || names.has(descriptor.name) || ids.has(Number(descriptor.id))
        || Object.keys(descriptor).some(key => !['id', 'name', 'asynchronous'].includes(key))) throw new ComputeError('COMPUTE_INVALID_INPUT', '自定义公式标识、名称或异步类型无效')
      names.add(descriptor.name); ids.add(Number(descriptor.id))
    }
  }
}
export function readFormulaRecalculationOutput(value: unknown, task: FormulaRecalculationTask): FormulaRecalculationOutput | null {
  if (!isRecord(value) || value.kind !== 'formulaRecalculation' || !(value.calculatedPositions instanceof Uint32Array) || value.calculatedPositions.length % 3
    || !(value.detailsBytes instanceof Uint8Array) || !Number.isSafeInteger(value.kernelCount) || Number(value.kernelCount) < 0
    || !Number.isSafeInteger(value.envelopeJsonConversions) || Number(value.envelopeJsonConversions) < 3) return null
  try { validateFormulaSnapshot(value.snapshot) } catch { return null }
  if (value.snapshot.values.length > task.params.sourceCells + task.params.maxCalculatedCells) return null
  for (const view of [...formulaWorkbookViews(value.snapshot), value.calculatedPositions, value.detailsBytes]) {
    if (!(view.buffer instanceof ArrayBuffer) || view.byteOffset !== 0 || view.byteLength !== view.buffer.byteLength) return null
  }
  return value as unknown as FormulaRecalculationOutput
}
