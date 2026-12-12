import { drawingAffinePoint, invertDrawingAffine } from '../../domain/drawing-affine.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { SHEET_DRAWING_CONTROL_ORDER, sheetDrawingPointInPane, type SheetDrawingControlPane, type SheetDrawingControls } from '../sheet-drawings/sheet-drawing-controls.ts'
import type { SheetDrawingPaneLayout } from '../sheet-drawings/sheet-drawing-viewport.ts'

type Point = { x: number; y: number }
const longSide = 24, shortSide = longSide / 4, stroke = 1.5

/** Crop controls use the window axes and a separate silhouette from normal selection grips. */
export function sheetImageCropControlPane(pane: SheetDrawingPaneLayout, zoom = 1): SheetDrawingControlPane {
  const { frame: { width, height, matrix }, clip } = pane
  const ux = Math.hypot(matrix.a, matrix.b), uy = Math.hypot(matrix.c, matrix.d)
  const point = (x: number, y: number) => drawingAffinePoint(matrix, x, y)
  const resize = SHEET_DRAWING_CONTROL_ORDER.map(handle => {
    const w = (handle === 'w' || handle === 'e' ? shortSide : longSide) * zoom
    const h = (handle === 'n' || handle === 's' ? shortSide : longSide) * zoom
    const x = handle.includes('w') ? (-3 * zoom + w / 2) / ux : handle.includes('e') ? width + (zoom - w / 2) / ux : width / 2
    const y = handle.includes('n') ? (-3 * zoom + h / 2) / uy : handle.includes('s') ? height + (zoom - h / 2) / uy : height / 2
    return { handle, width: w, height: h, radius: 0, angle: Math.atan2(matrix.b, matrix.a), center: point(x, y), cursor: `${handle}-resize` }
  })
  return { ...pane, controls: { resize, clip, outline: [point(0, 0), point(width, 0), point(width, height), point(0, height)], angle: Math.atan2(matrix.b, matrix.a) } }
}

/** Only the local 8px perimeter moves the window. The interior pans the underlying image. */
export function sheetImageCropWindowHit(pane: SheetDrawingPaneLayout, position: Point) {
  const { frame: { width, height, matrix }, clip } = pane
  if (position.x < clip.x || position.x >= clip.x + clip.width || position.y < clip.y || position.y >= clip.y + clip.height) return false
  const { x, y } = drawingAffinePoint(invertDrawingAffine(matrix), position.x, position.y)
  return x >= 0 && x <= width && y >= 0 && y <= height && Math.min(x, y, width - x, height - y) < 8
}

/** Partition the pane into convex outside pieces. Shared seams have zero area, so the 50% tint never stacks. */
export function sheetImageCropMaskCommands({ clip, outline }: SheetDrawingControls): DrawCommand[] {
  const { x, y, width, height } = clip, commands: DrawCommand[] = []
  let remaining = [{ x, y }, { x: x + width, y }, { x: x + width, y: y + height }, { x, y: y + height }]
  const center = { x: (outline[0]!.x + outline[2]!.x) / 2, y: (outline[0]!.y + outline[2]!.y) / 2 }
  for (let i = 0; i < 4 && remaining.length >= 3; i++) {
    const a = outline[i]!, b = outline[(i + 1) % 4]!
    const side = (p: Point) => (b.x - a.x) * (p.y - a.y) - (b.y - a.y) * (p.x - a.x)
    const direction = Math.sign(side(center)), inside: Point[] = [], outside: Point[] = []
    for (let j = 0; j < remaining.length; j++) {
      const p = remaining[j]!, q = remaining[(j + 1) % remaining.length]!, start = direction * side(p), end = direction * side(q)
      if (start >= 0) inside.push(p)
      if (start <= 0) outside.push(p)
      if (start * end < 0) {
        const t = start / (start - end), cross = { x: p.x + (q.x - p.x) * t, y: p.y + (q.y - p.y) * t }
        inside.push(cross); outside.push(cross)
      }
    }
    if (outside.length >= 3) commands.push({ kind: 'polygon', fill: 'rgba(0, 0, 0, 0.5)', points: outside, clip, drawingOverlay: true })
    remaining = inside
  }
  return commands
}

export function sheetImageCropGripCommands({ clip, resize }: SheetDrawingControls): DrawCommand[] {
  const commands: DrawCommand[] = []
  for (const { handle, width, height, center, angle } of resize) {
    const cos = Math.cos(angle), sin = Math.sin(angle), sx = handle.includes('e') ? -1 : 1, sy = handle.includes('s') ? -1 : 1
    const point = (u: number, v: number) => {
      const x = sx * (u - width / 2), y = sy * (v - height / 2)
      return { x: center.x + x * cos - y * sin, y: center.y + x * sin + y * cos }
    }
    const scale = Math.max(width, height) / longSide
    for (const d of [stroke * scale / 2, -stroke * scale / 2]) {
      const right = width + d, bottom = height + d, inner = shortSide * scale + d
      const points = handle.length === 1 ? [point(-d, -d), point(right, -d), point(right, bottom), point(-d, bottom)]
        : [point(-d, -d), point(right, -d), point(right, inner), point(inner, inner), point(inner, bottom), point(-d, bottom)]
      commands.push({ kind: 'polygon', points, fill: d > 0 ? '#ffffff' : '#000000', clip, drawingOverlay: true })
    }
  }
  return commands
}

/** MobileImageCropperController gives each rotated grip a minimum 44 CSS px box, independent of zoom. */
export function hitSheetImageCropControls(panes: readonly SheetDrawingControlPane[], point: Point, pointerType?: string) {
  const touch = pointerType === 'touch'
  let nearest: { layout: SheetDrawingControlPane; handle: SheetDrawingControls['resize'][number]['handle']; distance: number; cursor: string } | undefined
  for (const layout of panes) {
    if (!sheetDrawingPointInPane(point, layout.clip)) continue
    for (const grip of [...layout.controls.resize].reverse()) {
      const dx = point.x - grip.center.x, dy = point.y - grip.center.y, cos = Math.cos(grip.angle), sin = Math.sin(grip.angle)
      const strokeExtent = stroke * Math.max(grip.width, grip.height) / longSide
      const extent = (size: number) => (touch ? Math.max(44, size) : size + strokeExtent) / 2
      if (Math.abs(dx * cos + dy * sin) > extent(grip.width) || Math.abs(dy * cos - dx * sin) > extent(grip.height)) continue
      const hit = { layout, handle: grip.handle, cursor: grip.cursor, distance: Math.hypot(dx, dy) }
      if (!touch) return hit
      if (!nearest || hit.distance < nearest.distance) nearest = hit
    }
  }
  return nearest
}
