/** Ant's pointer slider uses 1% steps; Univer's focused handle uses 10% and 100%. */
export function handleZoomSliderKey(event: KeyboardEvent, percent: number, disabled: boolean | undefined, change: (value: number) => void, min = 10, max = 400): void {
  const target = event.target as Element | null
  if (disabled || event.defaultPrevented || event.isComposing || event.keyCode === 229
    || target?.nodeType !== 1 || typeof target.closest !== 'function' || !target.closest('[role="slider"]')) return
  let next: number
  switch (event.key) {
    case 'ArrowDown': case 'ArrowLeft': next = percent - 10; break
    case 'ArrowUp': case 'ArrowRight': next = percent + 10; break
    case 'PageDown': next = percent - 100; break
    case 'PageUp': next = percent + 100; break
    case 'Home': next = min; break
    case 'End': next = max; break
    default: return
  }
  event.preventDefault()
  event.stopPropagation()
  change(Math.max(min, Math.min(max, next)))
}
