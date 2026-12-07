import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { estimateFormulaRecalculationMemory, validateFormulaRecalculationTask } from './formula-recalculation-tasks.ts'
import { formulaValueBufferBytes, formulaValueBufferViews, readFormulaValueBuffer } from './formula-value-buffer.ts'
import type { FormulaBatchTask, FormulaBatchOutput } from './formula-batch-protocol.ts'

export function estimateFormulaBatchMemory(task: FormulaBatchTask) {
  const base = estimateFormulaRecalculationMemory({ kind: 'formulaRecalculation', snapshot: task.snapshot, params: task.params })
  const added = task.positions.byteLength + formulaValueBufferBytes(task.formulas)
  const preview = task.params.argumentPreview
  const observed = preview ? preview.arguments.length * (preview.maxSampleCells * 32 + 160) : 0
  return { inputBytes: base.inputBytes + added, estimatedPeakBytes: base.estimatedPeakBytes + added * 2 + task.params.expressionCount * 160 + observed }
}
export function validateFormulaBatchTask(value: unknown): asserts value is FormulaBatchTask {
  if (!isRecord(value) || value.kind !== 'formulaBatch' || !isRecord(value.params) || !(value.positions instanceof Uint32Array)
    || !(value.positions.buffer instanceof ArrayBuffer) || value.positions.byteOffset !== 0 || value.positions.byteLength !== value.positions.buffer.byteLength
    || !Number.isSafeInteger(value.params.expressionCount) || Number(value.params.expressionCount) < 0 || Number(value.params.expressionCount) > 1_000_000
    || value.positions.length !== Number(value.params.expressionCount) * 3 || value.params.previousCells !== 0) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次或真实表达式坐标无效')
  }
  const positions = value.positions
  const { expressionCount, argumentPreview, ...params } = value.params
  validateFormulaRecalculationTask({ kind: 'formulaRecalculation', snapshot: value.snapshot, params })
  if (argumentPreview !== undefined) {
    if (!isRecord(argumentPreview) || !Number.isSafeInteger(argumentPreview.functionExpression) || Number(argumentPreview.functionExpression) < 0
      || Number(argumentPreview.functionExpression) >= Number(expressionCount) || !Number.isSafeInteger(argumentPreview.maxSampleCells)
      || Number(argumentPreview.maxSampleCells) < 1 || Number(argumentPreview.maxSampleCells) > 256 || Number(expressionCount) > 512
      || !Array.isArray(argumentPreview.arguments) || argumentPreview.arguments.length > 255
      || Object.keys(argumentPreview).some(key => !['functionExpression', 'arguments', 'maxSampleCells'].includes(key))) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '函数参数预览的表达式或采样预算无效')
    }
    const expressions = new Set<number>(), argumentsSeen = new Set<number>()
    for (const item of argumentPreview.arguments) {
      if (!isRecord(item) || !Number.isSafeInteger(item.expression) || Number(item.expression) <= Number(argumentPreview.functionExpression)
        || Number(item.expression) >= Number(expressionCount) || !Number.isSafeInteger(item.argument) || Number(item.argument) < 0 || Number(item.argument) > 254
        || expressions.has(Number(item.expression)) || argumentsSeen.has(Number(item.argument))
        || Object.keys(item).some(key => !['expression', 'argument'].includes(key))) {
        throw new ComputeError('COMPUTE_INVALID_INPUT', '函数参数预览的映射无效')
      }
      const owner = Number(argumentPreview.functionExpression) * 3, target = Number(item.expression) * 3
      if (![0, 1, 2].every(offset => positions[owner + offset] === positions[target + offset])) {
        throw new ComputeError('COMPUTE_INVALID_INPUT', '函数及参数预览必须使用同一真实单元格上下文')
      }
      expressions.add(Number(item.expression)); argumentsSeen.add(Number(item.argument))
    }
  }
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
  const preview = task.params.argumentPreview
  if (preview) {
    if (!Array.isArray(value.argumentPreview) || value.argumentPreview.length !== preview.arguments.length) return null
    for (const state of value.argumentPreview) {
      if (!isRecord(state) || !['value', 'binding', 'function', 'unevaluated', 'invalid'].includes(String(state.kind))
        || Object.keys(state).some(key => !['kind', 'rows', 'columns', 'truncated'].includes(key))) return null
      if (state.kind === 'value') {
        if (!Number.isSafeInteger(state.rows) || Number(state.rows) < 1 || Number(state.rows) > 1_048_576
          || !Number.isSafeInteger(state.columns) || Number(state.columns) < 1 || Number(state.columns) > 16_384
          || typeof state.truncated !== 'boolean') return null
      } else if (state.rows !== undefined || state.columns !== undefined || state.truncated !== undefined) return null
    }
  } else if (value.argumentPreview !== undefined) return null
  return { kind: 'formulaBatch', positions: value.positions, data, kernelCount: Number(value.kernelCount),
    ...(preview ? { argumentPreview: value.argumentPreview as FormulaBatchOutput['argumentPreview'] } : {}) }
}
