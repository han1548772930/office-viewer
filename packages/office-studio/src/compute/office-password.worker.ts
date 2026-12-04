import type { LoadedComputeWasm } from './wasm.worker.ts'
import { readOfficePasswordOutput, validateOfficePasswordTask, type OfficePasswordTask } from './office-password-protocol.ts'
import { ComputeError } from './errors.ts'
import { requireIndependentOutput, readBoundaryCopyStats, requireMatchingWasmResult, requireWasmTaskControl, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'

export async function calculateOfficePassword(loaded: LoadedComputeWasm, task: OfficePasswordTask, context: WasmTaskControl,
  check: () => void, progress: (ratio: number) => void) {
  requireWasmTaskControl(context, 'officePassword'); validateOfficePasswordTask(task); check()
  const owner = (() => {
    try { return loaded.module.create_office_password(task.input, { context, params: task.params }) }
    finally { task.input.fill(0) }
  })()
  try {
    let done = false
    while (!done) { check(); done = owner.step(256); progress(owner.progress()); await loaded.module.compute_yield(); check() }
    const result = owner.finish()
    try {
      const hash = result.copy_hash(), metadata = requireMatchingWasmResult(result.metadata(), context)
      const output = readOfficePasswordOutput({ kind: 'officePassword', hash }, task.params)
      if (!output || metadata.byteLength !== hash.byteLength) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', 'Office 密码摘要结果无效。')
      const buffers = [requireIndependentOutput(hash, loaded.memory)]
      check(); progress(1)
      return { output, buffers, boundary: readBoundaryCopyStats(metadata.transfer) }
    } finally { result.free() }
  } finally { owner.free() }
}
