import { h, onScopeDispose, ref, watch, type VNode } from 'vue'

/** Constrain translation in viewport coordinates, keeping the title reachable on small screens. */
export function sheetDialogOffset(origin: { x: number; y: number }, delta: { x: number; y: number },
  bounds: Pick<DOMRect, 'left' | 'top' | 'width' | 'height'>, viewport: { width: number; height: number }) {
  const limit = (value: number, extent: number) => Math.max(0, Math.min(value, extent))
  return { x: origin.x + limit(bounds.left + delta.x, viewport.width - bounds.width) - bounds.left,
    y: origin.y + limit(bounds.top + delta.y, viewport.height - bounds.height) - bounds.top }
}

/** Move a modeless Ant dialog from its title without losing the active range input. */
export function useSheetDialogDrag(canDrag: () => boolean) {
  const position = ref({ x: 0, y: 0 })
  let releaseDrag: (() => void) | undefined
  function startDrag(event: PointerEvent) {
    if (event.button !== 0 || !event.isPrimary || !canDrag() || ![event.clientX, event.clientY].every(Number.isFinite)) return
    const target = event.currentTarget as HTMLElement, start = { x: event.clientX, y: event.clientY },
      pointerId = event.pointerId, { x: originX, y: originY } = position.value, document = target.ownerDocument
    releaseDrag?.()
    const dialog = target.closest('[role="dialog"]') ?? target.closest('.ant-modal')
    if (!target.isConnected || !dialog) return
    const bounds = dialog.getBoundingClientRect()
    try { target.setPointerCapture(pointerId) } catch { return }
    event.preventDefault()
    const stop = () => releaseDrag?.()
    const move = (next: PointerEvent) => {
      if (next.pointerId !== pointerId) return
      if (!target.isConnected || !canDrag() || ![next.clientX, next.clientY].every(Number.isFinite)) { stop(); return }
      position.value = sheetDialogOffset({ x: originX, y: originY }, { x: next.clientX - start.x, y: next.clientY - start.y }, bounds,
        { width: document.documentElement.clientWidth, height: document.documentElement.clientHeight })
    }
    const end = (next: PointerEvent) => { if (next.pointerId === pointerId) { move(next); stop() } }
    const cancel = (next: PointerEvent) => { if (next.pointerId === pointerId) stop() }
    const visibility = () => { if (document.hidden) stop() }
    const key = (next: KeyboardEvent) => { if (next.key === 'Escape' && !next.isComposing) stop() }
    target.addEventListener('pointermove', move); target.addEventListener('pointerup', end)
    target.addEventListener('pointercancel', cancel); target.addEventListener('lostpointercapture', cancel)
    document.defaultView?.addEventListener('blur', stop); document.addEventListener('visibilitychange', visibility)
    document.addEventListener('keydown', key)
    releaseDrag = () => {
      releaseDrag = undefined
      target.removeEventListener('pointermove', move); target.removeEventListener('pointerup', end)
      target.removeEventListener('pointercancel', cancel); target.removeEventListener('lostpointercapture', cancel)
      document.defaultView?.removeEventListener('blur', stop); document.removeEventListener('visibilitychange', visibility)
      document.removeEventListener('keydown', key)
      if (target.hasPointerCapture(pointerId)) target.releasePointerCapture(pointerId)
    }
  }
  function resetDrag() { releaseDrag?.(); position.value = { x: 0, y: 0 } }
  // antdv-next 1.8.4 passes the original VNode directly to modalRender.
  const renderDialog = (node: VNode) => h('div', { style: { transform: `translate(${position.value.x}px, ${position.value.y}px)` } }, [node])
  watch(canDrag, allowed => { if (!allowed) releaseDrag?.() }, { flush: 'sync' })
  onScopeDispose(() => releaseDrag?.())
  return { startDrag, renderDialog, resetDrag }
}
