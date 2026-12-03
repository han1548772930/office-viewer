import type { LoadedComputeWasm } from './wasm.worker.ts'
import type { SparklineSamplesTask, SparklineSamplesOutput } from './sparkline-samples-protocol.ts'
import { sparklineSamplesOutputViews } from './sparkline-samples-protocol.ts'
import { validateSparklineSamplesTask, estimateSparklineSamplesMemory } from './sparkline-samples-tasks.ts'
import { readSparklineSamplesOutput } from './sparkline-samples-results.ts'
import { ComputeError } from './errors.ts'
import { readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult, requireWasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../platform/wasm/task-protocol.ts'

interface OwnedResult {
  copy_values(): Float64Array
  copy_x(): Float64Array
  copy_indices(): Uint32Array
  copy_flags(): Uint8Array
  copy_offsets(): Uint32Array
  metadata(): unknown
  free(): void
}
interface Stepper { step(budget: number): boolean; progress(): number; finish(): OwnedResult; free(): void }
const methods = (value: unknown, names: string[]): boolean => value !== null && typeof value === 'object'
  && names.every(name => typeof (value as Record<string, unknown>)[name] === 'function')
export async function calculateSparklineSamples(loaded: LoadedComputeWasm, task: SparklineSamplesTask, context: WasmTaskControl,
  checkCancellation: () => void, progress: (ratio: number) => void = () => {}): Promise<{ output: SparklineSamplesOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[] }> {
  requireWasmTaskControl(context, 'sparklineSamples'); validateSparklineSamplesTask(task)
  const memory = estimateSparklineSamplesMemory(task.params)
  if (memory.inputBytes > context.budget.maxInputBytes || memory.outputBytes > context.budget.maxOutputBytes || memory.estimatedPeakBytes > context.budget.maxWorkingBytes) {
    throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图样本计算超过当前任务预算。')
  }
  checkCancellation(); await loaded.module.compute_yield(); checkCancellation()
  const candidate: unknown = loaded.module.create_sparkline_samples(task.values, task.states, task.dates, task.offsets, { context, params: task.params })
  if (!methods(candidate, ['step', 'progress', 'finish', 'free'])) throw new ComputeError('COMPUTE_WASM_API_MISSING', '迷你图样本计算缺少 Rust 步进接口。')
  const stepper = candidate as Stepper
  try {
    let done = false
    while (!done) { checkCancellation(); done = stepper.step(16_384); progress(stepper.progress()); await loaded.module.compute_yield(); checkCancellation() }
    const result = stepper.finish()
    try {
      if (!methods(result, ['copy_values', 'copy_x', 'copy_indices', 'copy_flags', 'copy_offsets', 'metadata', 'free'])) {
        throw new ComputeError('COMPUTE_WASM_API_MISSING', '迷你图样本结果缺少所有权接口。')
      }
      const values = result.copy_values(), x = result.copy_x(), indices = result.copy_indices(), flags = result.copy_flags(), offsets = result.copy_offsets()
      const metadata = requireMatchingWasmResult(result.metadata(), context)
      const output = readSparklineSamplesOutput({ kind: 'sparklineSamples', values, x, indices, flags, offsets, summaries: metadata.summaries }, task.params)
      if (!output || metadata.valueLength !== values.length || metadata.offsetLength !== offsets.length
        || metadata.byteLength !== values.length * 21 + offsets.byteLength) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '迷你图样本结果与其分段和元数据不一致。')
      const buffers = sparklineSamplesOutputViews(output).map(view => requireIndependentOutput(view, loaded.memory))
      checkCancellation(); progress(1)
      return { output, boundary: readBoundaryCopyStats(metadata.transfer), buffers }
    } finally { result.free() }
  } finally { stepper.free() }
}
