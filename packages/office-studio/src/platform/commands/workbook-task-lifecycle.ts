import { ComputeError, normalizeComputeError } from '../../compute/errors.ts'

export interface WorkbookTaskOptions {
  signal?: AbortSignal
  timeoutMs?: number
}

/** One deadline and cancellation owner for every stage of a detached edit. */
export function workbookTaskLifecycle(options: WorkbookTaskOptions, assertOwnerCurrent: () => void) {
  const timeout = options.timeoutMs ?? 30_000
  if (!Number.isFinite(timeout) || timeout <= 0 || timeout > 2_147_483_647) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '工作簿准备超时时间无效')
  }
  const controller = new AbortController(), deadline = performance.now() + timeout
  let disposed = false
  const cancel = (error: unknown) => { if (!controller.signal.aborted) controller.abort(normalizeComputeError(error)) }
  const abort = () => cancel(new ComputeError('COMPUTE_CANCELLED', '工作簿准备已取消'))
  options.signal?.addEventListener('abort', abort, { once: true })
  if (options.signal?.aborted) abort()
  const check = () => {
    if (controller.signal.aborted) throw controller.signal.reason
    if (performance.now() >= deadline) {
      const error = new ComputeError('COMPUTE_TIMEOUT', '工作簿准备超过整体截止时间')
      cancel(error); throw error
    }
    try { assertOwnerCurrent() } catch (error) { cancel(error); throw error }
  }
  const timer = setInterval(() => {
    if (disposed || controller.signal.aborted) return
    try { check() } catch { /* The owning stage receives the same abort reason. */ }
  }, 50)
  return {
    signal: controller.signal,
    check,
    remainingTimeoutMs(): number { check(); return Math.max(1, deadline - performance.now()) },
    cancel,
    dispose(): void {
      if (disposed) return
      disposed = true; clearInterval(timer); options.signal?.removeEventListener('abort', abort)
    },
  }
}
