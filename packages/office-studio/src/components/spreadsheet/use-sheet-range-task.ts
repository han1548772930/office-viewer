import { getCurrentScope, onScopeDispose, shallowRef, watch } from 'vue'
import type { ShallowRef } from 'vue'
import { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import type { SheetRangeAsyncOptions } from '../../features/sheet-workbench/sheet-range-worker-plan.ts'

export interface SheetRangeUiTaskState { label: string; percent: number; processed: number; total: number | null }
export interface SheetRangeUiTaskRunOptions<T> {
  /** A command that has already published its transaction remains accepted even
   * when its own selection notifications revoke the preparation lease. */
  committed?: (result: T) => boolean
}
export interface SheetRangeUiTask {
  state: ShallowRef<SheetRangeUiTaskState | undefined>
  readonly compute: OfficeComputeClient
  run<T>(label: string, action: (options: SheetRangeAsyncOptions) => Promise<T>, options?: SheetRangeUiTaskRunOptions<T>): Promise<T>
  cancel(): void
  dispose(): void
}
/** One task and one lazy bounded compute owner for a controlled workbench.
 * Studio callers keep using Studio's compute client, with the same UI lease. */
export function useSheetRangeTask(target: () => unknown): SheetRangeUiTask {
  const state = shallowRef<SheetRangeUiTaskState>()
  let controller: AbortController | undefined, compute: OfficeComputeClient | undefined, closed = false
  const cancel = () => { controller?.abort(); controller = undefined; state.value = undefined }
  const stop = watch(target, cancel, { flush: 'sync' })
  const dispose = () => { if (closed) return; closed = true; cancel(); stop(); compute?.dispose(); compute = undefined }
  if (getCurrentScope()) onScopeDispose(dispose)
  return { state, get compute() { if (closed) throw new ComputeError('COMPUTE_DISPOSED', '工作台计算服务已释放'); return compute ??= new OfficeComputeClient() },
    cancel, dispose, async run(label, action, options) {
      if (closed) throw new ComputeError('COMPUTE_DISPOSED', '工作台计算服务已释放')
      cancel()
      const owner = new AbortController(); controller = owner
      state.value = { label, percent: 0, processed: 0, total: null }
      try {
        const result = await action({ signal: owner.signal, onProgress: progress => {
          if (controller !== owner || owner.signal.aborted) return
          state.value = { label, percent: Math.max(state.value?.percent ?? 0, progress.ratio * 100), processed: progress.processed, total: progress.total }
        } })
        if ((controller !== owner || owner.signal.aborted) && !options?.committed?.(result)) throw new ComputeError('COMPUTE_CANCELLED', '范围操作已取消')
        return result
      } finally { if (controller === owner) { controller = undefined; state.value = undefined } }
    } }
}
export const SHEET_RANGE_WORKER_THRESHOLD = 100_000
export function sheetRangeArea(range: { startRow: number; endRow: number; startCol: number; endCol: number }): number {
  return (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)
}
export function sheetPasteWorkArea(target: { startRow: number; endRow: number; startCol: number; endCol: number }, rows: number, columns: number): number {
  return Math.max(target.endRow - target.startRow + 1, rows) * Math.max(target.endCol - target.startCol + 1, columns)
}
