import type { PdfRectangle } from '../../api/pdf-facade.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { placeRotationHandle, type IRotationHandlePlacement } from '../../rendering/drawing-transformer-rotation.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'

export type PdfTransformControlMode = 'object' | 'table' | 'divider' | 'fixed-text' | 'move-only'
export type PdfObjectBounds = readonly [number, number, number, number]
export type PdfObjectHandle = 'left' | 'right' | 'top' | 'bottom' | 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right'
export type PdfObjectControl = PdfObjectHandle | 'rotate'
interface ResizeControl { handle: PdfObjectHandle; x: number; y: number; width: number; height: number; radius: number }
export interface PdfObjectControls {
  width: number; height: number; angle: number
  outline: readonly PdfPagePoint[]
  resize: readonly ResizeControl[]
  rotation?: IRotationHandlePlacement & { controlCenter: PdfPagePoint; iconCenter: PdfPagePoint }
}

// Fixed Univer engine-render transformer-config.ts / scene.transformer.ts.
// Source, copyright and Apache-2.0 adaptation: third_party/univer-transformer/NOTICE.
const BORDER_OFFSET = 3 // borderSpacing 2 + borderStrokeWidth 1
// PDF 1.6.3 measures the stem from the outline to the edge of the disk.
const ROTATE_RADIUS = 7
const ROTATE_OFFSET = BORDER_OFFSET + 21 + ROTATE_RADIUS
const VIEWPORT_CLEARANCE = 22

export function rotatedObjectPoint(point: PdfPagePoint, bounds: PdfObjectBounds, angle: number, width: number, height: number): PdfPagePoint {
  const cx = (bounds[0] + bounds[2]) / 2, cy = (bounds[1] + bounds[3]) / 2
  const radians = angle * Math.PI / 180, cosine = Math.cos(radians), sine = Math.sin(radians)
  const x = (point.x - cx) * width, y = (point.y - cy) * height
  return { x: cx + (x * cosine - y * sine) / width, y: cy + (x * sine + y * cosine) / height }
}

export function objectCorners(bounds: PdfObjectBounds, angle: number, width: number, height: number): readonly { handle: PdfObjectHandle; point: PdfPagePoint }[] {
  const [left, top, right, bottom] = bounds
  const corners: readonly [PdfObjectHandle, number, number][] = [['top-left', left, top], ['top-right', right, top], ['bottom-left', left, bottom], ['bottom-right', right, bottom]]
  return corners.map(([handle, x, y]) => ({ handle, point: rotatedObjectPoint({ x, y }, bounds, angle, width, height) }))
}

/** Controls are in displayed CSS pixels; their geometry is shared by drawing and picking. */
export function objectControlLayout(bounds: PdfObjectBounds, angle: number, width: number, height: number,
  viewport?: PdfRectangle, previousSide?: IRotationHandlePlacement['side'], mode: PdfTransformControlMode = 'object'): PdfObjectControls {
  const [left, top, right, bottom] = bounds
  const project = (x: number, y: number) => {
    const point = rotatedObjectPoint({ x, y }, bounds, angle, width, height)
    return { x: point.x * width, y: point.y * height }
  }
  const margin = mode === 'move-only' ? 0 : BORDER_OFFSET
  const l = left - margin / width, t = top - margin / height
  const r = right + margin / width, b = bottom + margin / height
  const outline = [project(l, t), project(r, t), project(r, b), project(l, b)]
  const resize: ResizeControl[] = []
  const layout = { width, height, angle, outline, resize }
  if (mode === 'move-only') return layout
  const add = (handle: PdfObjectHandle, x: number, y: number, w: number, h: number) => {
    resize.push({ handle, ...project(x, y), width: w, height: h, radius: Math.min(w, h) / 2 })
  }
  const cx = (left + right) / 2, cy = (top + bottom) / 2
  if (mode !== 'fixed-text') {
    if (mode !== 'divider') {
      add('top-left', l, t, 8, 8)
      add('top', cx, t, 16, 5)
      add('top-right', r, t, 8, 8)
    }
    add('right', r, cy, 5, 16)
    if (mode !== 'divider') {
      add('bottom-right', r, b, 8, 8)
      add('bottom', cx, b, 16, 5)
      add('bottom-left', l, b, 8, 8)
    }
    add('left', l, cy, 5, 16)
    if (mode !== 'object') return layout
  }
  const candidate = (side: 'top' | 'bottom') => {
    const direction = side === 'top' ? -1 : 1, edge = side === 'top' ? top : bottom
    return { side, center: project((left + right) / 2, edge + direction * ROTATE_OFFSET / height),
      attachment: project((left + right) / 2, edge + direction * BORDER_OFFSET / height) }
  }
  const visible = viewport ?? { x: 0, y: 0, width: 1, height: 1 }
  const placement = placeRotationHandle({
    bounds: { left: Math.max(0, visible.x) * width, top: Math.max(0, visible.y) * height,
      right: Math.min(1, visible.x + visible.width) * width, bottom: Math.min(1, visible.y + visible.height) * height },
    radius: VIEWPORT_CLEARANCE, artworkRadius: ROTATE_RADIUS + 1, preferred: candidate('bottom'), opposite: candidate('top'),
    corners: outline, previousSide,
    obstacles: [...resize.map(control => ({ x: control.x, y: control.y, radius: Math.hypot(control.width, control.height) / 2 })),
      { ...project((left + right) / 2, (top + bottom) / 2), radius: 0 }],
  })
  const rotation = placement && { ...placement, controlCenter: placement.center, iconCenter: placement.center }
  return { ...layout, rotation }
}

export function objectControlAt(controls: PdfObjectControls, point: PdfPagePoint, pointerType = 'mouse'): PdfObjectControl | undefined {
  const x = point.x * controls.width, y = point.y * controls.height
  const radians = controls.angle * Math.PI / 180, cosine = Math.cos(radians), sine = Math.sin(radians)
  const tolerance = pointerType === 'touch' ? 12 : 4
  const local = (center: PdfPagePoint) => {
    const dx = x - center.x, dy = y - center.y
    return { x: dx * cosine + dy * sine, y: dy * cosine - dx * sine }
  }
  if (controls.rotation) {
    const delta = local(controls.rotation.center)
    if (Math.max(Math.abs(delta.x), Math.abs(delta.y)) <= ROTATE_RADIUS + tolerance) return 'rotate'
  }
  // An exact pick takes precedence over every expanded target. Resolve ties
  // in clockwise order, leaving a narrow interior available for moving.
  for (const padding of [0, tolerance]) {
    let best: PdfObjectHandle | undefined, distance = Infinity
    let left = false, right = false, top = false, bottom = false
    for (const control of controls.resize) {
      const delta = local(control)
      if (Math.abs(delta.x) > control.width / 2 + padding || Math.abs(delta.y) > control.height / 2 + padding) continue
      const candidate = delta.x ** 2 + delta.y ** 2
      if (candidate < distance) { best = control.handle; distance = candidate }
      left ||= control.handle.includes('left')
      right ||= control.handle.includes('right')
      top ||= control.handle.includes('top')
      bottom ||= control.handle.includes('bottom')
    }
    if (!best) continue
    if (padding && ((left && right) || (top && bottom))) {
      const start = local(controls.outline[0]!), end = local(controls.outline[2]!)
      if (start.x > 0 && start.y > 0 && end.x < 0 && end.y < 0) return undefined
    }
    return best
  }
  return undefined
}

export function objectHandleAt(bounds: PdfObjectBounds, point: PdfPagePoint, width: number, height: number, angle = 0): PdfObjectHandle | undefined {
  const control = objectControlAt(objectControlLayout(bounds, angle, width, height), point)
  return control === 'rotate' ? undefined : control
}

export function pdfResizeCursor(handle: PdfObjectControl, angle: number) {
  if (handle === 'rotate') return 'grab'
  const diagonal = handle === 'left' || handle === 'right' ? 0 : handle === 'top' || handle === 'bottom' ? 90
    : handle === 'top-left' || handle === 'bottom-right' ? 45 : 135
  const sector = ((Math.round((diagonal + angle) / 45) % 4) + 4) % 4
  return (['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'] as const)[sector]
}

/** The reference rotates continuously about the physical center with no default snap. */
export function rotatedObjectAngle(bounds: PdfObjectBounds, origin: PdfPagePoint, point: PdfPagePoint, width: number, height: number, angle: number): number {
  const cx = (bounds[0] + bounds[2]) / 2, cy = (bounds[1] + bounds[3]) / 2
  const x = (point.x - cx) * width, y = (point.y - cy) * height
  if (Math.hypot(x, y) < 1) return angle
  const delta = Math.atan2(y, x) - Math.atan2((origin.y - cy) * height, (origin.x - cx) * width)
  return ((angle + delta * 180 / Math.PI) % 360 + 360) % 360
}

function roundedPoints(x: number, y: number, width: number, height: number, radius: number, angle: number): PdfPagePoint[] {
  const radians = angle * Math.PI / 180, cosine = Math.cos(radians), sine = Math.sin(radians)
  const r = Math.max(0, Math.min(radius, width / 2, height / 2))
  const points: PdfPagePoint[] = []
  for (let corner = 0; corner < 4; corner++) {
    const cx = (corner === 0 || corner === 3 ? 1 : -1) * (width / 2 - r)
    const cy = (corner < 2 ? 1 : -1) * (height / 2 - r)
    for (let step = 0; step <= 6; step++) {
      const direction = (corner + step / 6) * Math.PI / 2
      const px = cx + Math.cos(direction) * r, py = cy + Math.sin(direction) * r
      points.push({ x: x + px * cosine - py * sine, y: y + px * sine + py * cosine })
    }
  }
  return points
}

export function objectFrameCommands(bounds: PdfObjectBounds, angle: number, width: number, height: number, color: string, paper: string,
  screenScale: number, showHandles = true, layout?: PdfObjectControls, active?: PdfObjectControl): DrawCommand[] {
  const controls = layout ?? objectControlLayout(bounds, angle, width / screenScale, height / screenScale)
  const sx = width / controls.width, sy = height / controls.height
  const project = (point: PdfPagePoint) => ({ x: point.x * sx, y: point.y * sy })
  const commands: DrawCommand[] = []
  controls.outline.forEach((point, index) => {
    const a = project(point), b = project(controls.outline[(index + 1) % controls.outline.length]!)
    commands.push({ kind: 'line', x1: a.x, y1: a.y, x2: b.x, y2: b.y, color, width: screenScale })
  })
  if (!showHandles) return commands
  const grip = (x: number, y: number, w: number, h: number, radius: number, stroke: number, fill = paper) => {
    commands.push({ kind: 'polygon', points: roundedPoints(x, y, w + stroke, h + stroke, radius + stroke / 2, angle).map(project), fill: color },
      { kind: 'polygon', points: roundedPoints(x, y, w - stroke, h - stroke, Math.max(0, radius - stroke / 2), angle).map(project), fill })
  }
  const rotation = controls.rotation
  if (rotation) {
    const { center, controlCenter, iconCenter, attachment } = rotation
    {
      const distance = Math.hypot(center.x - attachment.x, center.y - attachment.y), t = Math.max(0, 1 - ROTATE_RADIUS / Math.max(distance, 1))
      const a = project(attachment), b = project({ x: attachment.x + (center.x - attachment.x) * t, y: attachment.y + (center.y - attachment.y) * t })
      commands.push({ kind: 'line', x1: a.x, y1: a.y, x2: b.x, y2: b.y, color, width: screenScale })
    }
    grip(controlCenter.x, controlCenter.y, 2 * ROTATE_RADIUS, 2 * ROTATE_RADIUS, ROTATE_RADIUS, 1)
    const radians = angle * Math.PI / 180, cosine = Math.cos(radians), sine = Math.sin(radians)
    const iconPoint = (x: number, y: number) => {
      const dx = (x - 12) * 10 / 24, dy = (y - 12) * 10 / 24
      return project({ x: iconCenter.x + dx * cosine - dy * sine, y: iconCenter.y + dx * sine + dy * cosine })
    }
    const segment = (a: PdfPagePoint, b: PdfPagePoint) => commands.push({ kind: 'line', x1: a.x, y1: a.y, x2: b.x, y2: b.y, color, width: 1.25 * screenScale, lineCap: 'round' })
    let previous = iconPoint(21, 12)
    for (let step = 1; step <= 24; step++) {
      const a = step * Math.PI * 1.5 / 24, next = iconPoint(12 + Math.cos(a) * 9, 12 + Math.sin(a) * 9)
      segment(previous, next); previous = next
    }
    for (let step = 1; step <= 8; step++) {
      const t = step / 8, u = 1 - t
      const next = iconPoint(u ** 3 * 12 + 3 * u ** 2 * t * 14.52 + 3 * u * t ** 2 * 16.93 + t ** 3 * 18.74,
        u ** 3 * 3 + 3 * u ** 2 * t * 3 + 3 * u * t ** 2 * 4 + t ** 3 * 5.74)
      segment(previous, next); previous = next
    }
    segment(previous, iconPoint(21, 8)); segment(iconPoint(21, 3), iconPoint(21, 8)); segment(iconPoint(21, 8), iconPoint(16, 8))
  }
  for (const control of controls.resize) grip(control.x, control.y, control.width, control.height, control.radius, 1.5, active === control.handle ? color : paper)
  return commands
}
