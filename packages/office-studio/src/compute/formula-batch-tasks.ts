import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { estimateFormulaRecalculationMemory, validateFormulaRecalculationTask } from './formula-recalculation-tasks.ts'
import { formulaValueBufferBytes, formulaValueBufferViews, readFormulaValueBuffer } from './formula-value-buffer.ts'
import type { FormulaBatchTask, FormulaBatchOutput } from './formula-batch-protocol.ts'

export function estimateFormulaBatchMemory(task: FormulaBatchTask) {
  const base = estimateFormulaRecalculationMemory({ kind: 'formulaRecalculation', snapshot: task.snapshot, params: task.params })
  const added = task.positions.byteLength + formulaValueBufferBytes(task.formulas)
  return { inputBytes: base.inputBytes + added, estimatedPeakBytes: base.estimatedPeakBytes + added * 2 + task.params.expressionCount * 160 }
}
export function validateFormulaBatchTask(value: unknown): asserts value is FormulaBatchTask {
  if (!isRecord(value) || value.kind !== 'formulaBatch' || !isRecord(value.params) || !(value.positions instanceof Uint32Array)
    || !(value.positions.buffer instanceof ArrayBuffer) || value.positions.byteOffset !== 0 || value.positions.byteLength !== value.positions.buffer.byteLength
    || !Number.isSafeInteger(value.params.expressionCount) || Number(value.params.expressionCount) < 0 || Number(value.params.expressionCount) > 1_000_000
    || value.positions.length !== Number(value.params.expressionCount) * 3 || value.params.previousCells !== 0) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次或真实表达式坐标无效')
  }
  const { expressionCount, ...params } = value.params
  validateFormulaRecalculationTask({ kind: 'formulaRecalculation', snapshot: value.snapshot, params })
  const formulas = readFormulaValueBuffer(value.formulas, 0xffff_ffff)
  if (!formulas || formulas.values.length !== expressionCount || new Set([...formulaValueBufferViews(formulas), value.positions].map(view => view.buffer)).size !== 5) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次必须使用独立的值缓冲区')
  }
}
export function readFormulaBatchOutput(value: unknown, task: FormulaBatchTask): FormulaBatchOutput | null {
  if (!isRecord(value) || value.kind !== 'formulaBatch' || !(value.positions instanceof Uint32Array)
    || value.positions.length !== task.params.expressionCount * 5 || !(value.positions.buffer instanceof ArrayBuffer)
    || value.positions.byteOffset !== 0 || value.positions.byteLength !== value.positions.buffer.byteLength
    || !Number.isSafeInteger(value.kernelCount) || Number(value.kernelCount) < 0) return null
  const data = readFormulaValueBuffer(value.data, 0xffff_ffff)
  const positions = value.positions
  if (!data || data.values.length > task.params.maxCalculatedCells || formulaValueBufferViews(data).some(view => view.buffer === positions.buffer)) return null
  return { kind: 'formulaBatch', positions: value.positions, data, kernelCount: Number(value.kernelCount) }
}
