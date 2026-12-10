/** Ant's pointer slider uses 1% steps; Univer's focused handle uses 10% and 100%. */
export function handleZoomSliderKey(event: KeyboardEvent, percent: number, disabled: boolean | undefined, change: (value: number) => void): void {
  if (disabled || event.defaultPrevented || event.isComposing || event.keyCode === 229
    || !(event.target instanceof Element) || !event.target.closest('[role="slider"]')) return
  let next: number
  switch (event.key) {
    case 'ArrowDown': case 'ArrowLeft': next = percent - 10; break
    case 'ArrowUp': case 'ArrowRight': next = percent + 10; break
    case 'PageDown': next = percent - 100; break
    case 'PageUp': next = percent + 100; break
    case 'Home': next = 10; break
    case 'End': next = 400; break
    default: return
  }
  event.preventDefault()
  event.stopPropagation()
  change(Math.max(10, Math.min(400, next)))
}
