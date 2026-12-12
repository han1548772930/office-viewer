import { h, onScopeDispose, ref, watch, type VNode } from 'vue'

/** Move a modeless Ant dialog from its title without losing the active range input. */
export function useSheetDialogDrag(canDrag: () => boolean) {
  const position = ref({ x: 0, y: 0 })
  let releaseDrag: (() => void) | undefined
  function startDrag(event: PointerEvent) {
    if (event.button !== 0 || !event.isPrimary || !canDrag() || ![event.clientX, event.clientY].every(Number.isFinite)) return
    const target = event.currentTarget as HTMLElement, start = { x: event.clientX, y: event.clientY },
      pointerId = event.pointerId, { x: originX, y: originY } = position.value, document = target.ownerDocument
    releaseDrag?.()
    if (!target.isConnected) return
    try { target.setPointerCapture(pointerId) } catch { return }
    event.preventDefault()
    const stop = () => releaseDrag?.()
    const move = (next: PointerEvent) => {
      if (next.pointerId !== pointerId) return
      if (!target.isConnected || !canDrag() || ![next.clientX, next.clientY].every(Number.isFinite)) { stop(); return }
      position.value = { x: originX + next.clientX - start.x, y: originY + next.clientY - start.y }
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
