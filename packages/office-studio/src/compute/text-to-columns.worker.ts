import type { LoadedComputeWasm } from './wasm.worker.ts'
import type { TextToColumnsTask, TextToColumnsOutput } from './text-to-columns-protocol.ts'
import { readTextToColumnsOutput, textToColumnsMemory, validateTextToColumnsTask } from './text-to-columns-protocol.ts'
import { ComputeError } from './errors.ts'
import { requireIndependentOutput, readBoundaryCopyStats, requireMatchingWasmResult, requireWasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../platform/wasm/task-protocol.ts'

export async function calculateTextToColumns(loaded: LoadedComputeWasm, task: TextToColumnsTask, context: WasmTaskControl,
  check: () => void, progress: (ratio: number) => void): Promise<{ output: TextToColumnsOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[] }> {
  requireWasmTaskControl(context, 'textToColumns'); validateTextToColumnsTask(task)
  const memory = textToColumnsMemory(task.params)
  if (memory.inputBytes > context.budget.maxInputBytes || memory.outputBytes > context.budget.maxOutputBytes
    || memory.estimatedPeakBytes > context.budget.maxWorkingBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '文本分列超过当前任务内存预算。')
  check()
  const owner = loaded.module.create_text_to_columns(task.text, task.offsets, { context, params: task.params })
  try {
    let done = false
    while (!done) { check(); done = owner.step(16_384); progress(owner.progress()); await loaded.module.compute_yield(); check() }
    const result = owner.finish()
    try {
      const text = result.copy_text(), fields = result.copy_fields(), rows = result.copy_rows()
      const metadata = requireMatchingWasmResult(result.metadata(), context)
      const output = readTextToColumnsOutput({ kind: 'textToColumns', text, fields, rows }, task.params)
      if (!output || metadata.byteLength !== text.byteLength + fields.byteLength + rows.byteLength) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '文本分列结果或复制元数据无效。')
      const buffers = [text, fields, rows].map(view => requireIndependentOutput(view, loaded.memory))
      check(); progress(1)
      return { output, buffers, boundary: readBoundaryCopyStats(metadata.transfer) }
    } finally { result.free() }
  } finally { owner.free() }
}
