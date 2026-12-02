import type { LoadedComputeWasm, WasmDrawingMLEffectResult } from './wasm.worker'
import type { DrawingMLEffectTask, DrawingMLEffectOutput } from './drawingml-effect-protocol'
import { readDrawingMLEffectOutput } from './drawingml-effect-tasks'
import { ComputeError } from './errors'
import { requireMatchingWasmResult, requireIndependentOutput, readBoundaryCopyStats, type WasmTaskControl, type BoundaryCopyStats } from '../platform/wasm/task-protocol'

export async function calculateDrawingMLEffects(loaded: LoadedComputeWasm, task: DrawingMLEffectTask, context: WasmTaskControl,
  checkCancellation: () => void, progress: (ratio: number) => void): Promise<{ output: DrawingMLEffectOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[] }> {
  const stepper = loaded.module.create_drawingml_effects(task.layers, { context, params: task.params })
  try {
    let done = false
    while (!done) {
      checkCancellation()
      done = stepper.step(4)
      progress(stepper.progress())
      await loaded.module.compute_yield()
      checkCancellation()
    }
    const result: WasmDrawingMLEffectResult = stepper.finish()
    try {
      const pixels = result.copy_pixels(), buffer = requireIndependentOutput(pixels, loaded.memory)
      const metadata = requireMatchingWasmResult(result.metadata(), context)
      const output = readDrawingMLEffectOutput({ ...metadata, kind: task.kind, pixels }, task.params)
      if (!output || metadata.byteLength !== pixels.byteLength) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', 'DrawingML 效果结果与任务不一致。')
      checkCancellation()
      return { output, buffers: [buffer], boundary: readBoundaryCopyStats(metadata.transfer) }
    } finally { result.free() }
  } finally { stepper.free() }
}
