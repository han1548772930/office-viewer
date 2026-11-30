import { computed, onScopeDispose, shallowRef, watch } from 'vue'
import { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError, normalizeComputeError } from '../../compute/errors.ts'
import type { SheetFindMatch, SheetFindRequest } from '../../features/sheet-find-replace/sheet-find-replace.ts'
import { querySheetFindMatches, type SheetFindProgress } from '../../features/sheet-find-replace/sheet-find-query.ts'

export interface SheetFindHostRequest extends SheetFindRequest { unitId: string; baseRevision: number }
type FindStatus = 'idle' | 'searching' | 'ready' | 'cancelled' | 'failed'
interface FindView {
  request?: SheetFindHostRequest
  status: FindStatus
  matches: SheetFindMatch[]
  progress?: SheetFindProgress
  errorCode?: string
}

export function useSheetFindResults(read: () => SheetFindHostRequest | undefined, compute?: Pick<OfficeComputeClient, 'submit'>) {
  const empty: SheetFindMatch[] = [], idle: FindView = { status: 'idle', matches: empty }
  const view = shallowRef<FindView>(idle)
  let pending: AbortController | undefined, owned: OfficeComputeClient | undefined, stopped = false

  function refresh(): void {
    if (stopped) return
    const request = read(), previous = pending, controller = new AbortController()
    pending = controller
    previous?.abort()
    if (pending !== controller) return
    const current = () => !stopped && pending === controller && !controller.signal.aborted && read() === request
    if (!request?.query.text) {
      pending = undefined
      view.value = idle
      return
    }
    const fail = (cause: unknown) => {
      if (!current()) return
      pending = undefined
      const failure = normalizeComputeError(cause)
      view.value = { request, status: 'failed', matches: empty, errorCode: failure.code }
    }
    const publish = (matches: SheetFindMatch[]) => {
      if (!current()) return
      pending = undefined
      view.value = { request, status: 'ready', matches }
    }
    try {
      const result = querySheetFindMatches(request, {
        compute: () => compute ?? (owned ??= new OfficeComputeClient()),
        unitId: request.unitId, baseRevision: request.baseRevision, signal: controller.signal,
        assertCurrent: () => {
          if (!current()) throw new ComputeError('COMPUTE_STALE_RESULT', '查找的原目标已更新')
        },
        onProgress: progress => {
          if (current()) view.value = { request, status: 'searching', matches: empty, progress }
        },
      })
      if (Array.isArray(result)) publish(result)
      else {
        if (current()) view.value = { request, status: 'searching', matches: empty, progress: { phase: 'scanning', examined: 0 } }
        void result.then(publish, fail)
      }
    } catch (cause) { fail(cause) }
  }

  function cancel(): void {
    const controller = pending
    if (!controller) return
    const request = read()
    pending = undefined
    controller.abort()
    if (!pending && read() === request) view.value = { request, status: 'cancelled', matches: empty }
  }

  watch(read, refresh, { immediate: true })
  onScopeDispose(() => {
    stopped = true
    pending?.abort()
    pending = undefined
    owned?.dispose()
  })
  const live = computed(() => view.value.request === read() ? view.value : idle)
  return { matches: computed(() => live.value.matches), status: computed(() => live.value.status),
    progress: computed(() => live.value.progress), errorCode: computed(() => live.value.errorCode), refresh, cancel }
}
