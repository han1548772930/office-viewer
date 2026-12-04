import type { LineCommand, RectCommand, RenderRect } from './contracts'

export function intersectRect(a: RenderRect, b: RenderRect): RenderRect {
  const x = Math.max(a.x, b.x), y = Math.max(a.y, b.y)
  return { x, y, width: Math.max(0, Math.min(a.x + a.width, b.x + b.width) - x), height: Math.max(0, Math.min(a.y + a.height, b.y + b.height) - y) }
}

export function containsPoint(rect: RenderRect, x: number, y: number): boolean {
  return x >= rect.x && y >= rect.y && x < rect.x + rect.width && y < rect.y + rect.height
}

function pixelStroke(center: number, pixels: number, scale: number): { start: number; size: number } {
  return { start: Math.round(center * scale - pixels / 2) / scale, size: pixels / scale }
}

/** Quantize thickness once using the surface DPR. Use the two actual backing
 * scales only for placement: rounding each axis's thickness can disagree. */
export function pixelAlignedRectStroke(rect: RenderRect, width: number, scaleX: number, scaleY: number, strokeRatio: number): RenderRect[] {
  if (!Number.isFinite(width) || width <= 0) return []
  const pixels = Math.max(1, Math.round(width * strokeRatio))
  const left = pixelStroke(rect.x, pixels, scaleX), right = pixelStroke(rect.x + rect.width, pixels, scaleX)
  const top = pixelStroke(rect.y, pixels, scaleY), bottom = pixelStroke(rect.y + rect.height, pixels, scaleY)
  const span = right.start + right.size - left.start, middleY = top.start + top.size
  // When the frame is smaller than its stroke, paint the union once.
  if (bottom.start <= middleY) return [{ x: left.start, y: top.start, width: span, height: bottom.start + bottom.size - top.start }]
  const middleHeight = bottom.start - middleY
  const sides: RenderRect[] = [
    { x: left.start, y: top.start, width: span, height: top.size },
    { x: left.start, y: bottom.start, width: span, height: bottom.size },
    { x: left.start, y: middleY, width: right.start <= left.start + left.size ? span : left.size, height: middleHeight },
  ]
  if (right.start > left.start + left.size) sides.push({ x: right.start, y: middleY, width: right.size, height: middleHeight })
  return sides
}

export function pixelAlignedLineStroke(line: { x1: number; y1: number; x2: number; y2: number },
  width: number, scaleX: number, scaleY: number, strokeRatio: number): RenderRect | undefined {
  if (!Number.isFinite(width) || width <= 0) return
  const pixels = Math.max(1, Math.round(width * strokeRatio))
  if (line.x1 === line.x2) {
    const stroke = pixelStroke(line.x1, pixels, scaleX), y = Math.round(Math.min(line.y1, line.y2) * scaleY) / scaleY
    return { x: stroke.start, y, width: stroke.size, height: Math.max(0, Math.round(Math.max(line.y1, line.y2) * scaleY) / scaleY - y) }
  }
  if (line.y1 === line.y2) {
    const stroke = pixelStroke(line.y1, pixels, scaleY), x = Math.round(Math.min(line.x1, line.x2) * scaleX) / scaleX
    return { x, y: stroke.start, width: Math.max(0, Math.round(Math.max(line.x1, line.x2) * scaleX) / scaleX - x), height: stroke.size }
  }
}

/** Neighboring panes share the same half-open boundary in backing pixels. */
export function pixelAlignedClipRect(clip: RenderRect, scaleX: number, scaleY: number): RenderRect {
  const x = Math.round(clip.x * scaleX) / scaleX, y = Math.round(clip.y * scaleY) / scaleY
  const right = Math.round((clip.x + clip.width) * scaleX) / scaleX, bottom = Math.round((clip.y + clip.height) * scaleY) / scaleY
  return { x, y, width: Math.max(0, right - x), height: Math.max(0, bottom - y) }
}

/** Undefined leaves the vector path in charge, including affine, locally
 * clipped and diagonal strokes. A rectangle's fill keeps its own clip. */
export function pixelAlignedStrokeRects(command: LineCommand | RectCommand,
  scaleX: number, scaleY: number, strokeRatio: number): RenderRect[] | undefined {
  if (!command.pixelSnap || command.matrix || command.localClip) return
  if (command.dash?.some(length => length > 0)) return
  if (command.kind === 'line' && command.lineCap && command.lineCap !== 'butt') return
  let rects: RenderRect[]
  const widthRatio = command.physicalPixelWidth ? 1 : strokeRatio
  if (command.kind === 'rect') {
    if (!command.stroke || command.width < 0 || command.height < 0) return
    rects = pixelAlignedRectStroke(command, command.strokeWidth ?? 1, scaleX, scaleY, widthRatio)
  } else {
    if (command.x1 !== command.x2 && command.y1 !== command.y2) return
    const rect = pixelAlignedLineStroke(command, command.width ?? 1, scaleX, scaleY, widthRatio)
    rects = rect ? [rect] : []
  }
  if (!command.clip) return rects
  const clip = pixelAlignedClipRect(command.clip, scaleX, scaleY)
  let length = 0
  for (const rect of rects) {
    if (rect.x >= clip.x && rect.y >= clip.y && rect.x + rect.width <= clip.x + clip.width && rect.y + rect.height <= clip.y + clip.height) {
      if (rect.width > 0 && rect.height > 0) rects[length++] = rect
    } else {
      const clipped = intersectRect(rect, clip)
      if (clipped.width > 0 && clipped.height > 0) rects[length++] = clipped
    }
  }
  rects.length = length
  return rects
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
