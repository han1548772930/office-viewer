import { PDF_SELECT_OBJECT_TOOL, PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { pdfObjectInteractive } from '../../features/pdf/pdf-content-object-model.ts'
import type { PdfContentObject, PdfContentObjectInput } from '../../api/pdf-facade.ts'
import { pdfTableCellAtOffset, pdfTableRangeAtCell, type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { hitPdfWordArt } from '../../features/pdf/pdf-word-art.ts'
import { pdfDefaultElementInsertionFrame } from '../../features/pdf/pdf-content-placement.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'
import { objectCorners, rotatedObjectPoint as rotatedPoint, type PdfObjectBounds, type PdfObjectHandle } from './pdf-object-controls.ts'
export { objectControlAt, objectControlLayout, objectCorners, objectFrameCommands, objectHandleAt, pdfResizeCursor, rotatedObjectAngle, type PdfObjectBounds, type PdfObjectControl, type PdfObjectControls, type PdfObjectHandle } from './pdf-object-controls.ts'

/** Test transformed axis-aligned extents; a common edge counts as an intersection. */
export function pdfMarqueeObjects(objects: readonly PdfContentObject[], box: PdfObjectBounds, width: number, height: number,
  contain: boolean, previous: readonly string[] = []): string[] {
  const [left, top, right, bottom] = box
  const retained = new Set(previous)
  return objects.filter(object => {
    if (!pdfObjectInteractive(object)) return false
    if (retained.has(object.id)) return true
    const corners = objectCorners(object.bounds, object.angle, width, height)
    const xs = corners.map(c => c.point.x), ys = corners.map(c => c.point.y)
    return contain ? left <= Math.min(...xs) && top <= Math.min(...ys) && right >= Math.max(...xs) && bottom >= Math.max(...ys)
      : left <= Math.max(...xs) && top <= Math.max(...ys) && right >= Math.min(...xs) && bottom >= Math.min(...ys)
  }).map(object => object.id)
}

export type PdfObjectTool = typeof PDF_SELECT_OBJECT_TOOL | PdfContentObjectInput['kind']

const clamp = (value: number, minimum = 0, maximum = 1) => Math.max(minimum, Math.min(maximum, value))

export type PdfPlacement = { kind: 'text'; vertical?: boolean } | { kind: 'paragraph' } |
  { kind: 'list'; preset: import('../../features/pdf/pdf-structured-content.ts').PdfListPreset } |
  { kind: 'table'; rows: number; columns: number }

/** PDF 1.6.3 pdfs-ui tc + pdfs w_/T_/E_/O_: preset and minimum sizes are in
 * unrotated PDF points. Canvas consumes normalized, rotated display bounds. */
export function pdfPlacementBounds(spec: PdfPlacement, start: PdfPagePoint, displayWidth: number, displayHeight: number,
  end?: PdfPagePoint, rotation = 0): PdfObjectBounds | undefined {
  if ([start, ...(end ? [end] : [])].some(p => !Number.isFinite(p.x) || !Number.isFinite(p.y) || p.x < 0 || p.x > 1 || p.y < 0 || p.y > 1)) return
  if (spec.kind === PdfObjectKind.TABLE && ![spec.rows, spec.columns].every(value => Number.isInteger(value) && value >= 1 && value <= 50)) return
  const turned = rotation % 180 !== 0, width = turned ? displayHeight : displayWidth, height = turned ? displayWidth : displayHeight
  const minW = spec.kind === PdfObjectKind.TABLE ? spec.columns * 24 : 12, minH = spec.kind === PdfObjectKind.TABLE ? spec.rows * 18 : 15
  if (!Number.isFinite(width) || !Number.isFinite(height) || width < minW || height < minH
    || ![width, height].every(value => Number.isSafeInteger(Math.round(value * 12_700)))) return
  const frame = pdfDefaultElementInsertionFrame(width, height, spec)
  let w = frame[2] - frame[0], h = frame[3] - frame[1]
  if (spec.kind === PdfObjectKind.TEXT && spec.vertical) [w, h] = [h, w]
  const a = rotateFraction(start, -rotation), b = end ? rotateFraction(end, -rotation) : a
  w = clamp(end ? Math.abs(b.x - a.x) : w / width, minW / width, 1)
  h = clamp(end ? Math.abs(b.y - a.y) : h / height, minH / height, 1)
  const left = clamp(Math.min(a.x, b.x), 0, 1 - w), top = clamp(Math.min(a.y, b.y), 0, 1 - h)
  const tl = rotateFraction({ x: left, y: top }, rotation), br = rotateFraction({ x: left + w, y: top + h }, rotation)
  return [Math.min(tl.x, br.x), Math.min(tl.y, br.y), Math.max(tl.x, br.x), Math.max(tl.y, br.y)]
}

export function pdfTextPlacementBounds(at: PdfPagePoint, width: number, height: number, end?: PdfPagePoint, vertical = false) {
  return pdfPlacementBounds({ kind: 'text', vertical }, at, width, height, end)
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

function reflectFraction(point: PdfPagePoint, object: PdfContentObject): PdfPagePoint {
  return { x: object.flipX ? 1 - point.x : point.x, y: object.flipY ? 1 - point.y : point.y }
}

export function tableCellAtPoint(object: PdfContentObject, point: PdfPagePoint, width: number, height: number, pageRotation: number): PdfTableCellPosition | undefined {
  const table = object.body
  if (table?.kind !== PdfObjectKind.TABLE || !pdfObjectInteractive(object)) return
  const { x, y } = rotatedPoint(point, object.bounds, -object.angle, width, height)
  const [left, top, right, bottom] = object.bounds
  if (x < left || x > right || y < top || y > bottom) return
  const local = reflectFraction(rotateFraction({ x: (x - left) / (right - left), y: (y - top) / (bottom - top) }, object.basisRotation - pageRotation), object)
  const row = pdfTableCellAtOffset(table.rowSizes, local.y), column = pdfTableCellAtOffset(table.columnSizes, local.x)
  const cell = pdfTableRangeAtCell(table, { row, column })
  return { row: cell.top, column: cell.left }
}

export function tableCellFrameCommands(object: PdfContentObject, bounds: PdfObjectBounds, cell: PdfTableCellPosition, width: number, height: number, pageRotation: number, color: string, fill: string): DrawCommand[] {
  const table = object.body
  if (table?.kind !== PdfObjectKind.TABLE || cell.row >= table.rowCount || cell.column >= table.columnCount || cell.row < 0 || cell.column < 0) return []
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
    const { x, y } = rotateFraction(reflectFraction(point, object), pageRotation - object.basisRotation)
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
  // Reconstructing an unchanged edge from the center can push an off-page
  // anchor outside by one ULP, incorrectly clamping the entire drag to zero.
  const candidate: PdfObjectBounds = angle === 0
    ? [fromLeft ? left + localX : left, fromTop ? top + localY : top,
      fromLeft ? right : right + localX, fromTop ? bottom : bottom + localY]
    : [cx - newWidth / 2, cy - newHeight / 2, cx + newWidth / 2, cy + newHeight / 2]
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
    if (!pdfObjectInteractive(object)) continue
    const [left, top, right, bottom] = object.bounds
    const local = rotatedPoint(point, object.bounds, -object.angle, width, height)
    const tolerance = object.kind === PdfObjectKind.LINE || object.kind === PdfObjectKind.DIVIDER ? 5 : 2
    if (local.x < left - tolerance / width || local.x > right + tolerance / width || local.y < top - tolerance / height || local.y > bottom + tolerance / height) continue
    if (object.wordArt && object.text.trim() && !object.fill && !object.stroke) {
      const horizontal = (pageRotation - object.basisRotation) % 180 === 0
      const w = (right - left) * width, h = (bottom - top) * height
      const authored = reflectFraction(rotateFraction({ x: (local.x - left) / (right - left), y: (local.y - top) / (bottom - top) }, object.basisRotation - pageRotation), object)
      if (!hitPdfWordArt(object.wordArt, [authored.x, authored.y], horizontal ? w : h, horizontal ? h : w, tolerance)) continue
    }
    if (object.kind === PdfObjectKind.ELLIPSE) {
      const x = (local.x - (left + right) / 2) / ((right - left) / 2 + tolerance / width)
      const y = (local.y - (top + bottom) / 2) / ((bottom - top) / 2 + tolerance / height)
      if (x * x + y * y > 1) continue
    }
    if (object.kind === PdfObjectKind.LINE) {
      const flipped = (object.flipX !== !!object.flipY) !== (Math.abs(pageRotation - object.basisRotation) % 180 === 90)
      const startX = flipped ? right : left, endX = flipped ? left : right
      const dx = (endX - startX) * width, dy = (bottom - top) * height
      const px = (local.x - startX) * width, py = (local.y - top) * height
      const length = dx * dx + dy * dy, t = length ? clamp((px * dx + py * dy) / length) : 0
      if (Math.hypot(px - dx * t, py - dy * t) > tolerance) continue
    }
    if (object.kind === PdfObjectKind.DIVIDER) {
      const vertical = Math.abs(pageRotation - object.basisRotation) % 180 === 90
      const distance = vertical ? Math.abs(local.x - (left + right) / 2) * width : Math.abs(local.y - (top + bottom) / 2) * height
      if (distance > tolerance) continue
    }
    return object
  }
}

/** Pending text placement in PDF 1.6.3 pdfs-ui Ry: transparent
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

/** PDF 1.6.3 Ry preview marks are constructed in page orientation and projected into the Canvas. */
export function pdfPlacementPreview(spec: PdfPlacement, bounds: PdfObjectBounds, width: number, height: number,
  css: number, point: number, color: string, tint: string, muted: string, rotation: number): DrawCommand[] {
  const x = bounds[0] * width, y = bounds[1] * height, w = (bounds[2] - bounds[0]) * width, h = (bounds[3] - bounds[1]) * height
  const turned = rotation % 180 !== 0, u = turned ? h : w, v = turned ? w : h
  const pos = (a: number, b: number) => {
    const p = rotateFraction({ x: a / u, y: b / v }, rotation)
    return { x: x + p.x * w, y: y + p.y * h }
  }
  const cmds: DrawCommand[] = [{ kind: 'rect', x, y, width: w, height: h, fill: spec.kind === PdfObjectKind.TEXT ? 'transparent' : tint,
    stroke: color, strokeWidth: css, dash: [5 * css, 3 * css] }]
  const line = (a: number, b: number, c: number, d: number) => {
    const from = pos(a, b), to = pos(c, d)
    cmds.push({ kind: 'line', x1: from.x, y1: from.y, x2: to.x, y2: to.y, width: css, color: muted })
  }
  if (spec.kind === PdfObjectKind.TEXT) {
    for (const cmd of pdfTextPreviewCommands([0, 0, 1, 1], u, v, css, point, color, spec.vertical)) {
      if (cmd.kind === 'line') line(cmd.x1, cmd.y1, cmd.x2, cmd.y2)
    }
  } else if (spec.kind === PdfObjectKind.TABLE) {
    for (let i = 1; i < spec.columns; i++) line(u * i / spec.columns, 0, u * i / spec.columns, v)
    for (let i = 1; i < spec.rows; i++) line(0, v * i / spec.rows, u, v * i / spec.rows)
  } else {
    const pad = Math.min(6 * point, u / 8)
    for (let i = 1; i <= 3; i++) {
      const row = v * i / 4
      if (spec.kind === PdfObjectKind.LIST) {
        const bullets: Record<string, string> = { unorderedDisc: '•', unorderedCircle: '◦', unorderedSquare: '▪', unorderedDiamond: '◆', unorderedCheck: '✓', unorderedArrow: '➜' }
        const marker = bullets[spec.preset] ?? (spec.preset === 'orderedAlpha' ? String.fromCharCode(64 + i) + '.' :
          spec.preset === 'orderedDecimalZero' ? '0' + i + '.' : i + (spec.preset === 'orderedDecimalParen' ? ')' : '.'))
        cmds.push({ kind: 'text', ...pos(pad, row), text: marker, color, font: (9 * point) + 'px sans-serif', baseline: 'alphabetic', rotation })
      }
      line(spec.kind === PdfObjectKind.LIST ? pad * 4 : pad, row, u - pad * (spec.kind === PdfObjectKind.PARAGRAPH && i === 3 ? 3 : 1), row)
    }
  }
  return cmds
}

export function objectDraftCommands(bounds: PdfObjectBounds, kind: PdfContentObject['kind'], flipX: boolean, width: number, height: number, color: string, fill: string): DrawCommand[] {
  const [left, top, right, bottom] = bounds
  const x = left * width, y = top * height, w = (right - left) * width, h = (bottom - top) * height
  if (kind === PdfObjectKind.LINE) return [{ kind: 'line', x1: flipX ? x + w : x, y1: y, x2: flipX ? x : x + w, y2: y + h, color, width: 2 }]
  if (kind === PdfObjectKind.DIVIDER) return [{ kind: 'line', x1: x, y1: y + h / 2, x2: x + w, y2: y + h / 2, color, width: 1 }]
  if (kind !== PdfObjectKind.ELLIPSE) return [{ kind: 'rect', x, y, width: w, height: h, fill, stroke: color, strokeWidth: 2 }]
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
