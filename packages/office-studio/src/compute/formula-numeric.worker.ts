import { ComputeError } from './errors.ts'
import { validateTask } from './tasks.ts'
import type { FormulaNumericOutput, FormulaNumericTask } from './formula-numeric-protocol.ts'
import { readFormulaNumericOutput } from './formula-numeric-results.ts'
import type { LoadedComputeWasm, WasmFormulaNumericResult, WasmStepper } from './wasm.worker.ts'
import { isRecord } from './protocol.ts'
import { readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult, requireWasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../platform/wasm/task-protocol.ts'

export async function calculateFormulaNumeric(loaded: LoadedComputeWasm, task: FormulaNumericTask, context: WasmTaskControl,
  checkCancellation: () => void, progress: (ratio: number) => void = () => {}): Promise<{ output: FormulaNumericOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[] }> {
  requireWasmTaskControl(context, 'formulaNumeric')
  validateTask(task, context.budget.maxWorkingBytes)
  checkCancellation(); await loaded.module.compute_yield(); checkCancellation()
  const candidate: unknown = loaded.module.create_formula_numeric(task.left, task.right, { context, params: task.params })
  if (!isRecord(candidate) || !['step', 'progress', 'finish', 'free'].every(key => typeof candidate[key] === 'function')) {
    throw new ComputeError('COMPUTE_WASM_API_MISSING', '公式数值计算缺少 Rust 步进接口')
  }
  const stepper = candidate as unknown as WasmStepper<WasmFormulaNumericResult>
  try {
    let done = false
    while (!done) {
      checkCancellation(); done = stepper.step(16_384); progress(stepper.progress())
      await loaded.module.compute_yield(); checkCancellation()
    }
    const result = stepper.finish()
    try {
      if (!result || !['copy_values', 'metadata', 'free'].every(key => typeof (result as unknown as Record<string, unknown>)[key] === 'function')) {
        throw new ComputeError('COMPUTE_WASM_API_MISSING', '公式数值计算缺少结果所有权接口')
      }
      const values = result.copy_values(), buffer = requireIndependentOutput(values, loaded.memory)
      const metadata = requireMatchingWasmResult(result.metadata(), context)
      if (metadata.valueLength !== values.length || metadata.byteLength !== values.byteLength) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式数值结果与元数据长度不一致')
      const output = readFormulaNumericOutput({ kind: 'formulaNumeric', values, status: metadata.status }, task.params)
      if (!output) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式数值结果状态或维度无效')
      return { output, boundary: readBoundaryCopyStats(metadata.transfer), buffers: [buffer] }
    } finally { result.free() }
  } finally { stepper.free() }
}
