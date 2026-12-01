import type { RenderRect } from './contracts'

export function intersectRect(a: RenderRect, b: RenderRect): RenderRect {
  const x = Math.max(a.x, b.x), y = Math.max(a.y, b.y)
  return { x, y, width: Math.max(0, Math.min(a.x + a.width, b.x + b.width) - x), height: Math.max(0, Math.min(a.y + a.height, b.y + b.height) - y) }
}

export function containsPoint(rect: RenderRect, x: number, y: number): boolean {
  return x >= rect.x && y >= rect.y && x < rect.x + rect.width && y < rect.y + rect.height
}

function pixelStroke(center: number, width: number, scale: number): { start: number; size: number } {
  const pixels = Math.max(1, Math.round(width * scale))
  return { start: Math.round(center * scale - pixels / 2) / scale, size: pixels / scale }
}

/** Grid borders keep one consistent integer thickness at fractional DPR/zoom.
 * Both drivers use their actual backing-store scales, after size rounding. */
export function pixelAlignedRectStroke(rect: RenderRect, width: number, scaleX: number, scaleY: number): RenderRect[] {
  if (width <= 0) return []
  const left = pixelStroke(rect.x, width, scaleX), right = pixelStroke(rect.x + rect.width, width, scaleX)
  const top = pixelStroke(rect.y, width, scaleY), bottom = pixelStroke(rect.y + rect.height, width, scaleY)
  const span = Math.max(0, right.start + right.size - left.start)
  const middleY = top.start + top.size, middleHeight = Math.max(0, bottom.start - middleY)
  return [
    { x: left.start, y: top.start, width: span, height: top.size },
    { x: left.start, y: bottom.start, width: span, height: bottom.size },
    { x: left.start, y: middleY, width: left.size, height: middleHeight },
    { x: right.start, y: middleY, width: right.size, height: middleHeight },
  ]
}

export function pixelAlignedLineStroke(line: { x1: number; y1: number; x2: number; y2: number },
  width: number, scaleX: number, scaleY: number): RenderRect | undefined {
  if (width <= 0) return
  if (line.x1 === line.x2) {
    const stroke = pixelStroke(line.x1, width, scaleX), y = Math.round(Math.min(line.y1, line.y2) * scaleY) / scaleY
    return { x: stroke.start, y, width: stroke.size, height: Math.max(0, Math.round(Math.max(line.y1, line.y2) * scaleY) / scaleY - y) }
  }
  if (line.y1 === line.y2) {
    const stroke = pixelStroke(line.y1, width, scaleY), x = Math.round(Math.min(line.x1, line.x2) * scaleX) / scaleX
    return { x, y: stroke.start, width: Math.max(0, Math.round(Math.max(line.x1, line.x2) * scaleX) / scaleX - x), height: stroke.size }
  }
}

export function parseColor(value: string): [number, number, number, number] {
  const hex = /^#([0-9a-f]{3,8})$/i.exec(value.trim())?.[1]
  if (hex) {
    const full = hex.length === 3 || hex.length === 4 ? [...hex].map(x => x + x).join('') : hex
    return [parseInt(full.slice(0, 2), 16) / 255, parseInt(full.slice(2, 4), 16) / 255, parseInt(full.slice(4, 6), 16) / 255, full.length === 8 ? parseInt(full.slice(6, 8), 16) / 255 : 1]
  }
  const rgba = /^rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:\s*[,/]\s*([\d.]+))?\s*\)$/i.exec(value.trim())
  if (rgba) return [Number(rgba[1]) / 255, Number(rgba[2]) / 255, Number(rgba[3]) / 255, rgba[4] === undefined ? 1 : Number(rgba[4])]
  const names: Record<string, [number, number, number, number]> = { transparent: [0, 0, 0, 0], white: [1, 1, 1, 1], black: [0, 0, 0, 1], red: [1, 0, 0, 1], blue: [0, 0, 1, 1] }
  return names[value.toLowerCase()] ?? [0, 0, 0, 1]
}
