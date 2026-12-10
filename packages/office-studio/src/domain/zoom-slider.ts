/** Fixed Univer 1.6.3 ui/views/slider/Slider.tsx: 100% occupies the rail midpoint. */
export function zoomPercentToPosition(percent: number, min = 10, max = 400): number {
  const value = Math.min(max, Math.max(min, Number.isFinite(percent) ? percent : 100))
  return value <= 100 ? (value - min) / (100 - min) * 50 : 50 + (value - 100) / (max - 100) * 50
}

/** Pointer positions round upward to a whole percentage, as in getRoundedSliderValue. */
export function zoomPositionToPercent(position: number, min = 10, max = 400): number {
  const ratio = Math.min(100, Math.max(0, Number.isFinite(position) ? position : 50))
  const percent = ratio <= 50 ? min + ratio / 50 * (100 - min) : 100 + (ratio - 50) / 50 * (max - 100)
  return Math.ceil(Math.min(max, Math.max(min, percent)) - 1e-9)
}
