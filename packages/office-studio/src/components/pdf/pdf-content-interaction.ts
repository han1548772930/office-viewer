import type { PdfContentObject, PdfContentObjectInput } from '../../api/pdf-facade.ts'
import { pdfTableCellAtOffset, pdfTableRangeAtCell, type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { hitPdfWordArt } from '../../features/pdf/pdf-word-art.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'

export type PdfObjectTool = 'select-object' | PdfContentObjectInput['kind']
export type PdfObjectBounds = readonly [number, number, number, number]
type SideHandle = 'left' | 'right' | 'top' | 'bottom'
export type PdfObjectHandle = SideHandle | 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right'

const clamp = (value: number, minimum = 0, maximum = 1) => Math.max(minimum, Math.min(maximum, value))

export function objectDrawBounds(origin: PdfPagePoint, current: PdfPagePoint, width: number, height: number, line: boolean): PdfObjectBounds | undefined {
  const left = clamp(Math.min(origin.x, current.x)), top = clamp(Math.min(origin.y, current.y))
  const right = clamp(Math.max(origin.x, current.x)), bottom = clamp(Math.max(origin.y, current.y))
  if (line ? Math.hypot((right - left) * width, (bottom - top) * height) < 3 : (right - left) * width < 3 || (bottom - top) * height < 3) return undefined
  const sizeX = line ? Math.min(1, 1 / width) : 0, sizeY = line ? Math.min(1, 1 / height) : 0
  return [Math.min(left, 1 - sizeX), Math.min(top, 1 - sizeY), Math.min(1, Math.max(left + sizeX, right)), Math.min(1, Math.max(top + sizeY, bottom))]
}

function rotatedPoint(point: PdfPagePoint, bounds: PdfObjectBounds, angle: number, width: number, height: number): PdfPagePoint {
  const cx = (bounds[0] + bounds[2]) / 2, cy = (bounds[1] + bounds[3]) / 2
  const radians = angle * Math.PI / 180, cosine = Math.cos(radians), sine = Math.sin(radians)
  const x = (point.x - cx) * width, y = (point.y - cy) * height
  return { x: cx + (x * cosine - y * sine) / width, y: cy + (x * sine + y * cosine) / height }
}

function rotateFraction({ x, y }: PdfPagePoint, degrees: number): PdfPagePoint {
  switch ((degrees + 360) % 360) {
    case 90: return { x: 1 - y, y: x }
    case 180: return { x: 1 - x, y: 1 - y }
    case 270: return { x: y, y: 1 - x }
    default: return { x, y }
  }
}

export function tableCellAtPoint(object: PdfContentObject, point: PdfPagePoint, width: number, height: number, pageRotation: number): PdfTableCellPosition | undefined {
  const table = object.body
  if (table?.kind !== 'table') return
  const { x, y } = rotatedPoint(point, object.bounds, -object.angle, width, height)
  const [left, top, right, bottom] = object.bounds
  if (x < left || x > right || y < top || y > bottom) return
  const local = rotateFraction({ x: (x - left) / (right - left), y: (y - top) / (bottom - top) }, object.basisRotation - pageRotation)
  const row = pdfTableCellAtOffset(table.rowSizes, local.y), column = pdfTableCellAtOffset(table.columnSizes, local.x)
  const cell = pdfTableRangeAtCell(table, { row, column })
  return { row: cell.top, column: cell.left }
}

export function tableCellFrameCommands(object: PdfContentObject, bounds: PdfObjectBounds, cell: PdfTableCellPosition, width: number, height: number, pageRotation: number, color: string, fill: string): DrawCommand[] {
  const table = object.body
  if (table?.kind !== 'table' || cell.row >= table.rowCount || cell.column >= table.columnCount || cell.row < 0 || cell.column < 0) return []
  const range = pdfTableRangeAtCell(table, cell)
  const fraction = (sizes: readonly number[], from: number, end: number) => {
    let total = 0, start = 0, stop = 0
    for (let index = 0; index < sizes.length; index++) {
      if (index === from) start = total
      total += sizes[index]!
      if (index === end) stop = total
    }
    return [start / total, stop / total] as const
  }
  const [left, right] = fraction(table.columnSizes, range.left, range.right)
  const [top, bottom] = fraction(table.rowSizes, range.top, range.bottom)
  const [x1, y1, x2, y2] = bounds
  const points = [{ x: left, y: top }, { x: right, y: top }, { x: right, y: bottom }, { x: left, y: bottom }].map(point => {
    const { x, y } = rotateFraction(point, pageRotation - object.basisRotation)
    const projected = rotatedPoint({ x: x1 + x * (x2 - x1), y: y1 + y * (y2 - y1) }, bounds, object.angle, width, height)
    return { x: projected.x * width, y: projected.y * height }
  })
  return [{ kind: 'polygon', points, fill }, ...points.map((point, index): DrawCommand => {
    const next = points[(index + 1) % points.length]!
    return { kind: 'line', x1: point.x, y1: point.y, x2: next.x, y2: next.y, color, width: 1.5 }
  })]
}

export function objectCorners(bounds: PdfObjectBounds, angle: number, width: number, height: number): readonly { handle: PdfObjectHandle; point: PdfPagePoint }[] {
  const [left, top, right, bottom] = bounds
  const corners: readonly [PdfObjectHandle, number, number][] = [['top-left', left, top], ['top-right', right, top], ['bottom-left', left, bottom], ['bottom-right', right, bottom]]
  return corners.map(([handle, x, y]) => ({ handle, point: rotatedPoint({ x, y }, bounds, angle, width, height) }))
}

function sideHandles(bounds: PdfObjectBounds, width: number, height: number, scale = 1) {
  const [l, t, r, b] = bounds
  const sides: { handle: SideHandle; x: number; y: number; w: number; h: number }[] = []
  // Do not overlap the corners when a page/object is small on screen.
  if ((r - l) * width >= 32 * scale) for (const handle of ['top', 'bottom'] as const)
    sides.push({ handle, x: (l + r) / 2, y: handle === 'top' ? t : b, w: 16 * scale, h: 5 * scale })
  if ((b - t) * height >= 32 * scale) for (const handle of ['left', 'right'] as const)
    sides.push({ handle, x: handle === 'left' ? l : r, y: (t + b) / 2, w: 5 * scale, h: 16 * scale })
  return sides
}

export function objectHandleAt(bounds: PdfObjectBounds, point: PdfPagePoint, width: number, height: number, angle = 0): PdfObjectHandle | undefined {
  const corner = objectCorners(bounds, angle, width, height).find(({ point: corner }) => Math.abs(point.x - corner.x) * width <= 6 && Math.abs(point.y - corner.y) * height <= 6)?.handle
  if (corner) return corner
  const local = rotatedPoint(point, bounds, -angle, width, height)
  return sideHandles(bounds, width, height).find(side => Math.abs(local.x - side.x) * width <= side.w / 2 + 2
    && Math.abs(local.y - side.y) * height <= side.h / 2 + 2)?.handle
}

/** Corner cursors rotate with the displayed object, not the physical monitor. */
export function pdfResizeCursor(handle: PdfObjectHandle, angle: number) {
  const diagonal = handle === 'left' || handle === 'right' ? 0 : handle === 'top' || handle === 'bottom' ? 90
    : handle === 'top-left' || handle === 'bottom-right' ? 45 : 135
  const sector = ((Math.round((diagonal + angle) / 45) % 4) + 4) % 4
  return (['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'] as const)[sector]
}

export function movedObjectBounds(bounds: PdfObjectBounds, dx: number, dy: number, width: number, height: number, handle?: PdfObjectHandle, angle = 0): PdfObjectBounds {
  const [left, top, right, bottom] = bounds
  if (!handle) {
    const x = clamp(dx, -left, 1 - right), y = clamp(dy, -top, 1 - bottom)
    return [left + x, top + y, right + x, bottom + y]
  }
  const minX = Math.min(right - left, 3 / width), minY = Math.min(bottom - top, 3 / height)
  const fromLeft = handle.endsWith('left'), fromTop = handle.startsWith('top')
  const horizontal = handle !== 'top' && handle !== 'bottom', vertical = handle !== 'left' && handle !== 'right'
  if (angle) {
    const radians = angle * Math.PI / 180, cosine = Math.cos(radians), sine = Math.sin(radians)
    const localX = (dx * width * cosine + dy * height * sine) / width
    const localY = (-dx * width * sine + dy * height * cosine) / height
    const adjustedX = !horizontal ? 0 : fromLeft ? clamp(localX, -(1 - right + left), right - left - minX) : clamp(localX, minX - (right - left), 1 - right + left)
    const adjustedY = !vertical ? 0 : fromTop ? clamp(localY, -(1 - bottom + top), bottom - top - minY) : clamp(localY, minY - (bottom - top), 1 - bottom + top)
    const w = right - left + adjustedX * (fromLeft ? -1 : 1), h = bottom - top + adjustedY * (fromTop ? -1 : 1)
    const cx = (left + right) / 2 + (adjustedX * width * cosine - adjustedY * height * sine) / (2 * width)
    const cy = (top + bottom) / 2 + (adjustedX * width * sine + adjustedY * height * cosine) / (2 * height)
    const x = clamp(cx - w / 2, 0, 1 - w), y = clamp(cy - h / 2, 0, 1 - h)
    return [x, y, x + w, y + h]
  }
  if (!horizontal) dx = 0
  if (!vertical) dy = 0
  return [fromLeft ? clamp(left + dx, 0, right - minX) : left, fromTop ? clamp(top + dy, 0, bottom - minY) : top,
    fromLeft ? right : clamp(right + dx, left + minX, 1), fromTop ? bottom : clamp(bottom + dy, top + minY, 1)]
}

export function hitContentObject(objects: readonly PdfContentObject[], point: PdfPagePoint, width: number, height: number, pageRotation: number): PdfContentObject | undefined {
  for (let index = objects.length - 1; index >= 0; index--) {
    const object = objects[index]!
    const [left, top, right, bottom] = object.bounds
    const local = rotatedPoint(point, object.bounds, -object.angle, width, height)
    const tolerance = object.kind === 'line' || object.kind === 'divider' ? 5 : 2
    if (local.x < left - tolerance / width || local.x > right + tolerance / width || local.y < top - tolerance / height || local.y > bottom + tolerance / height) continue
    if (object.wordArt && object.text.trim() && !object.fill && !object.stroke) {
      const horizontal = (pageRotation - object.basisRotation) % 180 === 0
      const w = (right - left) * width, h = (bottom - top) * height
      const authored = rotateFraction({ x: (local.x - left) / (right - left), y: (local.y - top) / (bottom - top) }, object.basisRotation - pageRotation)
      if (!hitPdfWordArt(object.wordArt, [authored.x, authored.y], horizontal ? w : h, horizontal ? h : w, tolerance)) continue
    }
    if (object.kind === 'ellipse') {
      const x = (local.x - (left + right) / 2) / ((right - left) / 2 + tolerance / width)
      const y = (local.y - (top + bottom) / 2) / ((bottom - top) / 2 + tolerance / height)
      if (x * x + y * y > 1) continue
    }
    if (object.kind === 'line') {
      const flipped = object.flipX !== (Math.abs(pageRotation - object.basisRotation) % 180 === 90)
      const startX = flipped ? right : left, endX = flipped ? left : right
      const dx = (endX - startX) * width, dy = (bottom - top) * height
      const px = (local.x - startX) * width, py = (local.y - top) * height
      const length = dx * dx + dy * dy, t = length ? clamp((px * dx + py * dy) / length) : 0
      if (Math.hypot(px - dx * t, py - dy * t) > tolerance) continue
    }
    if (object.kind === 'divider') {
      const vertical = Math.abs(pageRotation - object.basisRotation) % 180 === 90
      const distance = vertical ? Math.abs(local.x - (left + right) / 2) * width : Math.abs(local.y - (top + bottom) / 2) * height
      if (distance > tolerance) continue
    }
    return object
  }
}

export function objectFrameCommands(bounds: PdfObjectBounds, angle: number, width: number, height: number, color: string, paper: string, screenScale: number, showHandles = true): DrawCommand[] {
  // Univer DEFAULT_TRANSFORMER_CONFIG: dimensions are screen pixels, not PDF points.
  const size = 8 * screenScale
  const corners = objectCorners(bounds, angle, width, height).map(({ point }) => ({ x: point.x * width, y: point.y * height }))
  const [tl, tr, bl, br] = corners as [PdfPagePoint, PdfPagePoint, PdfPagePoint, PdfPagePoint]
  const perimeter = [tl, tr, br, bl, tl]
  const commands: DrawCommand[] = []
  for (let index = 1; index < perimeter.length; index++) {
    const a = perimeter[index - 1]!, b = perimeter[index]!
    commands.push({ kind: 'line', x1: a.x, y1: a.y, x2: b.x, y2: b.y, color, width: screenScale })
  }
  if (!showHandles) return commands
  for (const { x, y } of corners) commands.push({ kind: 'rect', x: x - size / 2, y: y - size / 2, width: size, height: size, fill: paper, stroke: color, strokeWidth: 1.5 * screenScale })
  for (const side of sideHandles(bounds, width, height, screenScale)) {
    const points = [[-1, -1], [1, -1], [1, 1], [-1, 1]].map(([sx, sy]) => {
      const p = rotatedPoint({ x: side.x + sx! * side.w / (2 * width), y: side.y + sy! * side.h / (2 * height) }, bounds, angle, width, height)
      return { x: p.x * width, y: p.y * height }
    })
    commands.push({ kind: 'polygon', points, fill: paper })
    points.forEach((p, index) => {
      const next = points[(index + 1) % points.length]!
      commands.push({ kind: 'line', x1: p.x, y1: p.y, x2: next.x, y2: next.y, color, width: 1.5 * screenScale })
    })
  }
  return commands
}

export function objectDraftCommands(bounds: PdfObjectBounds, kind: PdfContentObject['kind'], flipX: boolean, width: number, height: number, color: string, fill: string): DrawCommand[] {
  const [left, top, right, bottom] = bounds
  const x = left * width, y = top * height, w = (right - left) * width, h = (bottom - top) * height
  if (kind === 'line') return [{ kind: 'line', x1: flipX ? x + w : x, y1: y, x2: flipX ? x : x + w, y2: y + h, color, width: 2 }]
  if (kind === 'divider') return [{ kind: 'line', x1: x, y1: y + h / 2, x2: x + w, y2: y + h / 2, color, width: 1 }]
  if (kind !== 'ellipse') return [{ kind: 'rect', x, y, width: w, height: h, fill, stroke: color, strokeWidth: 2 }]
  const points = Array.from({ length: 48 }, (_, step) => {
    const angle = step * 2 * Math.PI / 48
    return { x: x + w / 2 * (1 + Math.cos(angle)), y: y + h / 2 * (1 + Math.sin(angle)) }
  })
  const commands: DrawCommand[] = [{ kind: 'polygon', points, fill }]
  for (let index = 0; index < points.length; index++) {
    const a = points[index]!, b = points[(index + 1) % points.length]!
    commands.push({ kind: 'line', x1: a.x, y1: a.y, x2: b.x, y2: b.y, color, width: 2 })
  }
  return commands
}
