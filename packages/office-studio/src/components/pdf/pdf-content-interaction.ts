import type { PdfContentObject, PdfContentObjectInput } from '../../api/pdf-facade.ts'
import { pdfTableCellAtOffset, pdfTableRangeAtCell, type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { hitPdfWordArt } from '../../features/pdf/pdf-word-art.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'
import { rotatedObjectPoint as rotatedPoint, type PdfObjectBounds, type PdfObjectHandle } from './pdf-object-controls.ts'
export { objectControlAt, objectControlLayout, objectCorners, objectFrameCommands, objectHandleAt, pdfResizeCursor, rotatedObjectAngle, type PdfObjectBounds, type PdfObjectControl, type PdfObjectControls, type PdfObjectHandle } from './pdf-object-controls.ts'

export type PdfObjectTool = 'select-object' | PdfContentObjectInput['kind']

const clamp = (value: number, minimum = 0, maximum = 1) => Math.max(minimum, Math.min(maximum, value))

/** Materialized PDF 1.5.2 placement: preset dimensions in points, drag minima
 * in CSS pixels converted to points (16 x 20 px at 96 dpi). */
export function pdfTextPlacementBounds(at: PdfPagePoint, pageWidth: number, pageHeight: number, end?: PdfPagePoint, vertical = false): PdfObjectBounds | undefined {
  if (pageWidth < 12 || pageHeight < 15) return
  const presetWidth = Math.min(132, Math.max(1, pageWidth - 72))
  const presetHeight = Math.min(33, Math.max(1, pageHeight - 72))
  const w = clamp(end ? Math.abs(end.x - at.x) : (vertical ? presetHeight : presetWidth) / pageWidth, 12 / pageWidth, 1)
  const h = clamp(end ? Math.abs(end.y - at.y) : (vertical ? presetWidth : presetHeight) / pageHeight, 15 / pageHeight, 1)
  const left = clamp(Math.min(at.x, end?.x ?? at.x), 0, 1 - w)
  const top = clamp(Math.min(at.y, end?.y ?? at.y), 0, 1 - h)
  return [left, top, left + w, top + h]
}

export function objectDrawBounds(origin: PdfPagePoint, current: PdfPagePoint, width: number, height: number, line: boolean): PdfObjectBounds | undefined {
  const left = clamp(Math.min(origin.x, current.x)), top = clamp(Math.min(origin.y, current.y))
  const right = clamp(Math.max(origin.x, current.x)), bottom = clamp(Math.max(origin.y, current.y))
  if (line ? Math.hypot((right - left) * width, (bottom - top) * height) < 3 : (right - left) * width < 3 || (bottom - top) * height < 3) return undefined
  const sizeX = line ? Math.min(1, 1 / width) : 0, sizeY = line ? Math.min(1, 1 / height) : 0
  return [Math.min(left, 1 - sizeX), Math.min(top, 1 - sizeY), Math.min(1, Math.max(left + sizeX, right)), Math.min(1, Math.max(top + sizeY, bottom))]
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

export interface PdfObjectResizeConstraint {
  keepRatio: boolean
  /** Normalized page dimensions, independent of the displayed zoom. */
  minimumWidth: number
  minimumHeight: number
}

/** Fixed scene.transformer.ts _fixMoveLtRb/_fixMoveLbRt and minimum-size
 * rules, followed by the PDF page boundary constraint. Interpolate the
 * whole candidate so a rotated resize keeps its opposite corner/edge.
 * Degenerate line axes do not acquire a minimum size; small existing objects do
 * not grow merely because a grip was picked. See univer-transformer/NOTICE. */
function constrainedObjectResize(bounds: PdfObjectBounds, dx: number, dy: number, width: number, height: number,
  handle: PdfObjectHandle, angle: number, constraint: PdfObjectResizeConstraint): PdfObjectBounds {
  const [left, top, right, bottom] = bounds
  const w = right - left, h = bottom - top
  const fromLeft = handle.endsWith('left'), fromTop = handle.startsWith('top')
  const horizontal = handle !== 'top' && handle !== 'bottom', vertical = handle !== 'left' && handle !== 'right'
  const radians = angle * Math.PI / 180, cosine = Math.cos(radians), sine = Math.sin(radians)
  let localX = horizontal ? (dx * width * cosine + dy * height * sine) / width : 0
  let localY = vertical ? (-dx * width * sine + dy * height * cosine) / height : 0
  const minX = Math.min(w, constraint.minimumWidth), minY = Math.min(h, constraint.minimumHeight)
  let newWidth: number, newHeight: number
  if (constraint.keepRatio && horizontal && vertical && w > 0 && h > 0 && Number.isFinite(w / h) && w / h > 0) {
    const ratio = w / h
    if (fromLeft === fromTop) {
      if ((w + localX) / (h + localY) > ratio) localY = localX / ratio
      else localX = localY * ratio
    } else {
      if (Math.abs((w - localX) / (h + localY)) > ratio) localY = -localX / ratio
      else localX = -localY * ratio
    }
    const scale = Math.max(minX / w, minY / h, 1 + localX * (fromLeft ? -1 : 1) / w)
    newWidth = w * scale; newHeight = h * scale
  } else {
    newWidth = horizontal ? Math.max(minX, w + localX * (fromLeft ? -1 : 1)) : w
    newHeight = vertical ? Math.max(minY, h + localY * (fromTop ? -1 : 1)) : h
  }
  localX = (newWidth - w) * (fromLeft ? -1 : 1)
  localY = (newHeight - h) * (fromTop ? -1 : 1)
  const cx = (left + right) / 2 + (localX * width * cosine - localY * height * sine) / (2 * width)
  const cy = (top + bottom) / 2 + (localX * width * sine + localY * height * cosine) / (2 * height)
  const candidate = [cx - newWidth / 2, cy - newHeight / 2, cx + newWidth / 2, cy + newHeight / 2] as const
  let fraction = 1
  for (let index = 0; index < candidate.length; index++) {
    const origin = bounds[index]!, value = candidate[index]!, delta = value - origin
    const minimum = Math.min(0, origin), maximum = Math.max(1, origin)
    if (value < minimum) fraction = Math.min(fraction, (minimum - origin) / delta)
    else if (value > maximum) fraction = Math.min(fraction, (maximum - origin) / delta)
  }
  const at = (index: number) => clamp(bounds[index]! + (candidate[index]! - bounds[index]!) * fraction, Math.min(0, bounds[index]!), Math.max(1, bounds[index]!))
  return [at(0), at(1), at(2), at(3)]
}

export function movedObjectBounds(bounds: PdfObjectBounds, dx: number, dy: number, width: number, height: number,
  handle?: PdfObjectHandle, angle = 0, constraint?: PdfObjectResizeConstraint): PdfObjectBounds {
  const [left, top, right, bottom] = bounds
  if (!handle) {
    const x = clamp(dx, -left, 1 - right), y = clamp(dy, -top, 1 - bottom)
    return [left + x, top + y, right + x, bottom + y]
  }
  if (constraint) return constrainedObjectResize(bounds, dx, dy, width, height, handle, angle, constraint)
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

/** Pending text placement in the shipped PDF UI (N_): transparent
 * interior, dashed perimeter and an I-beam sized in document space. */
export function pdfTextPreviewCommands(bounds: PdfObjectBounds, width: number, height: number, cssScale: number, pointScale: number, color: string, vertical = false): DrawCommand[] {
  const x = bounds[0] * width, y = bounds[1] * height
  const w = (bounds[2] - bounds[0]) * width, h = (bounds[3] - bounds[1]) * height
  const pad = Math.min(6 * pointScale, w / 8, h / 8), cap = Math.min(2.25 * pointScale, pad / 2)
  const cx = x + pad, start = y + pad, end = start + Math.min(12 * pointScale, h - 2 * pad)
  const line = (x1: number, y1: number, x2: number, y2: number): DrawCommand => ({ kind: 'line', x1, y1, x2, y2, color, width: cssScale })
  return [{ kind: 'rect', x, y, width: w, height: h, fill: 'transparent', stroke: color, strokeWidth: cssScale, dash: [5 * cssScale, 3 * cssScale] },
    ...(vertical ? (() => {
      const right = x + w - pad, left = right - Math.min(12 * pointScale, w - 2 * pad)
      return [line(left, start, right, start), line(left, start - cap, left, start + cap), line(right, start - cap, right, start + cap)]
    })() : [line(cx, start, cx, end), line(cx - cap, start, cx + cap, start), line(cx - cap, end, cx + cap, end)])]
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
