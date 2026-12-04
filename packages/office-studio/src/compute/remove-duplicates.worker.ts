import type { LoadedComputeWasm } from './wasm.worker.ts'
import type { RemoveDuplicatesTask, RemoveDuplicatesOutput } from './remove-duplicates-protocol.ts'
import { readRemoveDuplicatesOutput, removeDuplicatesMemory, validateRemoveDuplicatesTask } from './remove-duplicates-protocol.ts'
import { ComputeError } from './errors.ts'
import { requireIndependentOutput, readBoundaryCopyStats, requireMatchingWasmResult, requireWasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../platform/wasm/task-protocol.ts'

export async function calculateRemoveDuplicates(loaded: LoadedComputeWasm, task: RemoveDuplicatesTask, context: WasmTaskControl,
  check: () => void, progress: (ratio: number) => void): Promise<{ output: RemoveDuplicatesOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[] }> {
  requireWasmTaskControl(context, 'removeDuplicates'); validateRemoveDuplicatesTask(task)
  const memory = removeDuplicatesMemory(task.params)
  if (memory.inputBytes > context.budget.maxInputBytes || memory.outputBytes > context.budget.maxOutputBytes
    || memory.estimatedPeakBytes > context.budget.maxWorkingBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '删除重复项超过当前任务内存预算。')
  check()
  const owner = loaded.module.create_remove_duplicates(task.keys, { context, params: task.params })
  try {
    let done = false
    while (!done) { check(); done = owner.step(16_384); progress(owner.progress()); await loaded.module.compute_yield(); check() }
    const result = owner.finish()
    try {
      const indices = result.copy_indices(), metadata = requireMatchingWasmResult(result.metadata(), context)
      const output = readRemoveDuplicatesOutput({ kind: 'removeDuplicates', indices }, task.params)
      if (!output || metadata.byteLength !== indices.byteLength) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '删除重复项返回了无效的行索引。')
      const buffers = [requireIndependentOutput(indices, loaded.memory)]
      check(); progress(1)
      return { output, buffers, boundary: readBoundaryCopyStats(metadata.transfer) }
    } finally { result.free() }
  } finally { owner.free() }
}
