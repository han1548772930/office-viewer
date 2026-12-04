export const DEFAULT_SHEET_GRIDLINE_COLOR = '#d5d7dc'
const HEX_COLOR = /^#(?:[0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/i
const RGB_COLOR = /^rgba?\(\s*(?:\d+(?:\.\d+)?[,\s]+){2}\d+(?:\.\d+)?(?:\s*[,/]\s*(?:\d+(?:\.\d+)?|\.\d+))?\s*\)$/i
const cache = new Map<string, string>()
let probe: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null | undefined

/** Resolve CSS names and color functions once, not for each cell or frame.
 * Both renderers receive the same sRGB color instead of letting WebGPU's
 * numeric paint parser and the browser's CSS paint parser disagree. */
export function sheetGridlinePaint(value?: string): string {
  if (!value) return DEFAULT_SHEET_GRIDLINE_COLOR
  if (HEX_COLOR.test(value)) return value
  const cached = cache.get(value)
  if (cached !== undefined) return cached
  probe ??= typeof OffscreenCanvas === 'function' ? new OffscreenCanvas(1, 1).getContext('2d', { willReadFrequently: true })
    : typeof document !== 'undefined' ? Object.assign(document.createElement('canvas'), { width: 1, height: 1 }).getContext('2d', { willReadFrequently: true }) : null
  let result = RGB_COLOR.test(value) ? value : DEFAULT_SHEET_GRIDLINE_COLOR
  if (probe) {
    probe.fillStyle = DEFAULT_SHEET_GRIDLINE_COLOR
    probe.fillStyle = value
    const canonical = probe.fillStyle
    if (typeof canonical === 'string' && (HEX_COLOR.test(canonical) || RGB_COLOR.test(canonical))) result = canonical
    else {
      probe.clearRect(0, 0, 1, 1)
      probe.fillRect(0, 0, 1, 1)
      const [r, g, b, a] = probe.getImageData(0, 0, 1, 1).data
      result = `rgba(${r}, ${g}, ${b}, ${a / 255})`
    }
  }
  if (cache.size >= 64) cache.clear()
  cache.set(value, result)
  return result
}
