export const SHEET_IMAGE_TRANSPARENCIES = [0, 15, 30, 50, 65, 80] as const

export function sheetImageTransparency(opacity: number): number {
  return Math.min(100, Math.max(0, Math.round((1 - opacity) * 100)))
}
export function parseSheetImageTransparency(raw: string): number | undefined {
  const text = raw.trim().replace(/%$/, '').trim(), value = Number(text)
  return text && Number.isFinite(value) ? Math.min(100, Math.max(0, Math.round(value))) : undefined
}
export function stepSheetImageTransparency(value: number, key: string): number | undefined {
  switch (key) {
    case 'Home': return 0
    case 'End': return 100
    case 'ArrowUp': case 'ArrowRight': return Math.min(100, value + 1)
    case 'ArrowDown': case 'ArrowLeft': return Math.max(0, value - 1)
    case 'PageUp': return Math.min(100, value + 10)
    case 'PageDown': return Math.max(0, value - 10)
  }
}

/** One trailing sample per drag interval. Releasing the slider flushes synchronously. */
export function sheetImageTransparencyQueue(publish: (opacity: number) => void) {
  let timer: ReturnType<typeof setTimeout> | undefined, latest: number | undefined
  function clear() {
    if (timer !== undefined) clearTimeout(timer)
    timer = undefined; latest = undefined
  }
  function flush(value = latest) {
    clear()
    if (value !== undefined) publish((100 - value) / 100)
  }
  function drag(value: number) {
    latest = value
    timer ??= setTimeout(flush, 50)
  }
  return { clear, flush, drag }
}
