import { onBeforeUnmount, ref, watch } from 'vue'

export function usePdfHandTool(enabled: () => boolean, page: () => object | undefined) {
  const grabbing = ref(false)
  let press: { target: HTMLElement; id: number; x: number; y: number; left: number; top: number } | undefined

  function reset(): void {
    const current = press
    press = undefined
    grabbing.value = false
    if (current?.target.hasPointerCapture(current.id)) current.target.releasePointerCapture(current.id)
  }

  function down(event: PointerEvent): void {
    if (!enabled() || !event.isPrimary || event.button !== 0 || !(event.currentTarget instanceof HTMLElement)) return
    const target = event.currentTarget
    reset()
    press = { target, id: event.pointerId, x: event.clientX, y: event.clientY, left: target.scrollLeft, top: target.scrollTop }
  }

  function move(event: PointerEvent): void {
    const current = press
    if (!current || current.id !== event.pointerId || !enabled()) return
    const x = event.clientX - current.x, y = event.clientY - current.y
    if (!grabbing.value) {
      if (Math.hypot(x, y) <= 4) return
      current.target.setPointerCapture(current.id)
      grabbing.value = true
    }
    current.target.scrollTo({ left: current.left - x, top: current.top - y })
  }

  function end(event: PointerEvent): void { if (press?.id === event.pointerId) reset() }
  function leave(event: PointerEvent): void { if (!grabbing.value) end(event) }

  watch([enabled, page], reset)
  onBeforeUnmount(reset)
  return { grabbing, down, move, end, leave }
}
