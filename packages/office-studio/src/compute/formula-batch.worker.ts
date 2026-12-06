import { createFormulaExpressionSession, createFormulaRecalculationSession } from '../features/formula/formula-engine.ts'
import type { WorkbookModel } from '../domain/model.ts'
import { sheetFormulaHostPolicy } from '../features/sheet-workbench/sheet-formula-policy.ts'
import type { FormulaValue, FormulaExpressionArgumentValue } from '../features/formula/formula-types.ts'
import type { FormulaCustomResult } from '../features/formula/formula-custom-runtime.ts'
import { ComputeError } from './errors.ts'
import type { WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { LoadedComputeWasm } from './wasm.worker.ts'
import { decodeFormulaWorkbook } from './formula-workbook-codec.ts'
import { decodeFormulaValues, encodeFormulaValues, formulaValueBufferViews } from './formula-value-buffer.ts'
import { estimateFormulaBatchMemory } from './formula-batch-tasks.ts'
import type { FormulaBatchTask, FormulaBatchOutput, FormulaBatchArgumentPreviewState } from './formula-batch-protocol.ts'
import { FormulaKernelRunner, type FormulaFunctionInvoker } from './formula-kernel-runner.worker.ts'

export async function calculateFormulaBatch(loaded: LoadedComputeWasm, task: FormulaBatchTask, context: WasmTaskControl,
  check: () => void, progress: (ratio: number) => void, invoke?: FormulaFunctionInvoker,
  retained?: { workbook: WorkbookModel; stored: boolean }) {
  const runner = new FormulaKernelRunner(loaded, context, estimateFormulaBatchMemory(task).estimatedPeakBytes, check, invoke)
  try {
    const workbook = retained?.workbook ?? await decodeFormulaWorkbook(task.snapshot, context.budget.maxInputBytes, check, runner.yield)
    if (workbook.id !== context.unitId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式字符串批次工作簿标识不一致')
    const formulas = await decodeFormulaValues(task.formulas, check, runner.yield)
    const options = { ...sheetFormulaHostPolicy(task.params.userId), ...runner.options,
      now: new Date(task.params.now), randomSeed: task.params.randomSeed, numberFormatLocale: task.params.numberFormatLocale,
      maxCalculatedCells: task.params.maxCalculatedCells, customFunctions: task.params.customFunctions }
    const session = retained ? createFormulaExpressionSession(workbook, options) : createFormulaRecalculationSession(workbook, undefined, options)
    const positions = new Uint32Array(formulas.length * 5), values: FormulaValue[] = []
    const preview = task.params.argumentPreview
    const argumentTargets = new Map(preview?.arguments.map((target, index) => [target.expression, { ...target, index }]))
    const observedArguments = new Map<number, FormulaExpressionArgumentValue>()
    const argumentStates: FormulaBatchArgumentPreviewState[] = preview?.arguments.map(() => ({ kind: 'unevaluated' })) ?? []
    let functionSyntaxValid = false
    for (let index = 0; index < formulas.length; index++) {
      check()
      const formula = formulas[index], sheet = workbook.sheets[task.positions[index * 3]!]
      const row = task.positions[index * 3 + 1]!, column = task.positions[index * 3 + 2]!
      if (typeof formula !== 'string' || formula.length > 1_048_576 || !sheet || row >= 1_048_576 || column >= 16_384) {
        throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串、真实工作表或表达式坐标无效')
      }
      while (true) {
        try {
          const target = argumentTargets.get(index)
          let result: FormulaCustomResult | undefined
          if (target) {
            const observed = observedArguments.get(target.argument)
            result = observed?.value
            argumentStates[target.index] = observed ? { kind: observed.kind,
              ...(observed.kind === 'value' ? { rows: observed.rows!, columns: observed.columns!, truncated: observed.truncated! } : {}) }
              : { kind: functionSyntaxValid ? 'unevaluated' : 'invalid' }
          } else {
            const capture = preview && index === preview.functionExpression
            if (capture) observedArguments.clear()
            result = session.evaluateExpression(formula, sheet.id, { row, column },
              retained ? `${sheet.id}/${row}/${column}/${formula}` : String(index), retained?.stored,
              capture ? { maxSampleCells: preview.maxSampleCells, onValue: (argument, value) => { observedArguments.set(argument, value) } } : undefined)
            if (capture) functionSyntaxValid = result !== undefined
          }
          if (result !== undefined) {
            const array = result !== null && typeof result === 'object' && result.kind === 'array' ? result : undefined
            const count = array?.values.length ?? 1
            if (values.length + count > task.params.maxCalculatedCells) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式字符串批次结果超过累计输出预算')
            positions.set([values.length, array?.rows ?? 1, array?.columns ?? 1, Number(Boolean(array)), 1], index * 5)
            if (array) for (const value of array.values) values.push(value)
            else values.push(result as FormulaValue)
          }
          break
        } catch (error) { await runner.continue(error) }
      }
      progress(formulas.length ? (index + 1) / formulas.length : 1)
      if (index % 64 === 0) await runner.yield()
    }
    const data = await encodeFormulaValues(values, context.budget.maxOutputBytes - positions.byteLength, check, runner.yield)
    check()
    const output: FormulaBatchOutput = { kind: 'formulaBatch', positions, data, kernelCount: runner.kernelCount,
      ...(preview ? { argumentPreview: argumentStates } : {}) }
    return { output, boundary: runner.boundary, formulaFunctions: runner.formulaFunctions,
      buffers: [...formulaValueBufferViews(data), positions].map(view => view.buffer as ArrayBuffer) }
  } finally { runner.dispose() }
}
