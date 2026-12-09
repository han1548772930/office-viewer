import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { createPdfTransformPreview } from '../src/components/pdf/pdf-transform-preview.ts'

beforeEach(() => vi.useFakeTimers())
afterEach(() => vi.useRealTimers())

function fixture() {
  const requests: { value: number; signal: AbortSignal; resolve: (value: string) => void; reject: (reason: unknown) => void }[] = []
  const apply = vi.fn(), clear = vi.fn(), failed = vi.fn()
  const preview = createPdfTransformPreview<number, string>({
    render: (value, signal) => new Promise((resolve, reject) => requests.push({ value, signal, resolve, reject })),
    apply, clear, failed,
  })
  return { preview, requests, apply, clear, failed }
}

describe('PDF native transform preview scheduling', () => {
  it('coalesces pointer frames into one live render and the last pending transform', async () => {
    const h = fixture()
    try {
      h.preview.request(1)
      for (let frame = 2; frame <= 60; frame++) h.preview.request(frame)
      expect(h.requests.map(request => request.value)).toEqual([1])
      expect(h.requests[0]!.signal.aborted).toBe(false)
      h.requests[0]!.resolve('first real raster')
      await vi.advanceTimersByTimeAsync(124)
      expect(h.apply).toHaveBeenCalledWith(1, 'first real raster')
      expect(h.requests).toHaveLength(1)
      await vi.advanceTimersByTimeAsync(1)
      expect(h.requests.map(request => request.value)).toEqual([1, 60])
      h.requests[1]!.resolve('latest real raster')
      await vi.advanceTimersByTimeAsync(0)
      expect(h.apply).toHaveBeenLastCalledWith(60, 'latest real raster')
      await vi.advanceTimersByTimeAsync(1000)
      expect(h.requests).toHaveLength(2)
      expect(h.failed).not.toHaveBeenCalled()
    } finally { h.preview.dispose() }
  })

  it('aborts on gesture cancellation, clears the frame and ignores late native completion', async () => {
    const h = fixture()
    try {
      h.preview.request(1); h.preview.request(2)
      h.preview.cancel()
      expect(h.requests[0]!.signal.aborted).toBe(true)
      expect(h.clear).toHaveBeenCalledTimes(1)
      h.requests[0]!.resolve('stale')
      await vi.advanceTimersByTimeAsync(1000)
      expect(h.apply).not.toHaveBeenCalled()
      expect(h.requests).toHaveLength(1)
      h.preview.request(3)
      expect(h.requests[1]!.value).toBe(3)
      h.requests[1]!.resolve('current')
      await vi.advanceTimersByTimeAsync(0)
      expect(h.apply).toHaveBeenCalledWith(3, 'current')
    } finally { h.preview.dispose() }
  })

  it('removes a throttled pending job when the owner is disposed', async () => {
    const h = fixture()
    h.preview.request(1); h.requests[0]!.resolve('first')
    await vi.advanceTimersByTimeAsync(0)
    h.preview.request(2)
    h.preview.dispose()
    await vi.advanceTimersByTimeAsync(1000)
    h.preview.request(3)
    expect(h.requests).toHaveLength(1)
    expect(h.requests[0]!.signal.aborted).toBe(true)
  })

  it('stops retrying failed native work until the next gesture', async () => {
    const h = fixture()
    try {
      const error = new Error('native budget exceeded')
      h.preview.request(1); h.preview.request(2); h.requests[0]!.reject(error)
      await vi.advanceTimersByTimeAsync(1000)
      h.preview.request(3)
      expect(h.requests).toHaveLength(1)
      expect(h.apply).not.toHaveBeenCalled()
      expect(h.failed).toHaveBeenCalledExactlyOnceWith(error)
      expect(h.clear).toHaveBeenCalledTimes(1)
      h.preview.cancel(); h.preview.request(4)
      expect(h.requests[1]!.value).toBe(4)
    } finally { h.preview.dispose() }
  })
})
