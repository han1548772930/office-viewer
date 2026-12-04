import { ComputeError } from './errors.ts'

export interface ComputeDeadline { check(): void; remainingMs(): number }

/** One monotonic deadline spans host preparation, queued compute and publication.
 * Synchronous phases check cooperatively; this does not preempt a JS call. */
export function createComputeDeadline(timeoutMs = 30_000): ComputeDeadline {
  if (!Number.isFinite(timeoutMs) || timeoutMs <= 0 || timeoutMs > 2_147_483_647) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '超时时间超出有效范围。')
  }
  const expires = performance.now() + timeoutMs
  const remainingMs = () => {
    const remaining = expires - performance.now()
    if (remaining <= 0) throw new ComputeError('COMPUTE_TIMEOUT', '计算任务超时。')
    return remaining
  }
  return { check: () => { remainingMs() }, remainingMs }
}
