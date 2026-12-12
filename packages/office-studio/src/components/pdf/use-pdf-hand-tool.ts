import { onScopeDispose, ref, watch } from 'vue'
import { bindPdfPointerLifetime, capturePdfPointer, pdfPointerElement, releasePdfPointer, type PdfPointerLifetime } from './pdf-pointer-lifetime.ts'

export function usePdfHandTool(enabled: () => boolean, page: () => object | undefined, owner?: () => unknown) {
  const grabbing = ref(false)
  let press: { target: HTMLElement; id: number; x: number; y: number; left: number; top: number
    page: object | undefined; owner: unknown; lifetime: PdfPointerLifetime } | undefined

  function reset(): void {
    const current = press
    press = undefined
    grabbing.value = false
    if (!current) return
    current.lifetime.release()
    releasePdfPointer(current.target, current.id)
  }

  function down(event: PointerEvent): void {
    if (event.defaultPrevented || !enabled() || !event.isPrimary || event.button !== 0) return
    const target = pdfPointerElement(event.currentTarget)
    if (!target) return
    reset()
    const lifetime = bindPdfPointerLifetime(target, reset, event.pointerId)
    if (!lifetime.current()) { lifetime.release(); return }
    press = { target, id: event.pointerId, x: event.clientX, y: event.clientY, left: target.scrollLeft, top: target.scrollTop,
      page: page(), owner: owner?.(), lifetime }
  }

  function move(event: PointerEvent): void {
    const current = press
    if (!current || current.id !== event.pointerId) return
    if (!enabled() || page() !== current.page || owner?.() !== current.owner || !current.lifetime.current()) { reset(); return }
    const x = event.clientX - current.x, y = event.clientY - current.y
    if (!Number.isFinite(x) || !Number.isFinite(y)) { reset(); return }
    if (!grabbing.value) {
      if (Math.hypot(x, y) <= 4) return
      if (!capturePdfPointer(current.target, current.id)) { reset(); return }
      grabbing.value = true
    }
    event.preventDefault()
    current.target.scrollTo({ left: current.left - x, top: current.top - y })
  }

  function end(event: PointerEvent): void { if (press?.id === event.pointerId) reset() }
  function leave(event: PointerEvent): void { if (!grabbing.value) end(event) }

  watch([enabled, page, () => owner?.()], reset, { flush: 'sync' })
  onScopeDispose(reset)
  return { grabbing, down, move, end, leave, reset }
}
