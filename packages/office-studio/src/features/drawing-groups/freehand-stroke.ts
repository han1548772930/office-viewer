import type { ShapeRenderInput, SheetShapeData, SheetShapeGeometryPath } from '../../domain/sheet-shapes.ts'

export type FreehandTool = 'select' | 'pen' | 'highlighter' | 'eraser'
export interface FreehandStyle {
  tool: 'pen' | 'highlighter'
  color: string
  width: number
}
export interface FreehandPoint {
  x: number
  y: number
}

export const MAX_FREEHAND_POINTS = 4096
export const FREEHAND_MIN_WIDTH = 0.5
export const FREEHAND_MAX_WIDTH = 24
export const FREEHAND_GEOMETRY_GUIDE = { name: 'OfficeStudioFreehand', formula: 'val 1' } as const

// The geometry guide survives native DrawingML save/reopen with the visible path.
export function isFreehandGeometry(source: ShapeRenderInput['source']): boolean {
  return source.kind === 'custom' && source.geometry.guides.some(guide =>
    guide.name === FREEHAND_GEOMETRY_GUIDE.name && guide.formula === FREEHAND_GEOMETRY_GUIDE.formula)
}

export function freehandStrokeGeometry(points: readonly FreehandPoint[], style: FreehandStyle): {
  left: number; top: number; width: number; height: number
  source: ShapeRenderInput['source']; shapeData: SheetShapeData
} {
  if (!points.length || points.length > MAX_FREEHAND_POINTS
    || (style.tool !== 'pen' && style.tool !== 'highlighter')
    || !/^#[a-f\d]{6}$/i.test(style.color)
    || !Number.isFinite(style.width) || style.width < FREEHAND_MIN_WIDTH || style.width > FREEHAND_MAX_WIDTH) {
    throw new RangeError('笔迹或笔尖设置无效。')
  }
  let left = Infinity, right = -Infinity, top = Infinity, bottom = -Infinity
  for (const point of points) {
    if (!Number.isFinite(point.x) || !Number.isFinite(point.y)) throw new RangeError('笔迹坐标无效。')
    left = Math.min(left, point.x); right = Math.max(right, point.x)
    top = Math.min(top, point.y); bottom = Math.max(bottom, point.y)
  }
  const radius = style.width / 2
  left -= radius; top -= radius
  const width = right - left + radius, height = bottom - top + radius
  const commands: SheetShapeGeometryPath['commands'] = points.map((point, index) => ({
    kind: index ? 'line' : 'move', values: [point.x - left, point.y - top],
  }))
  if (commands.length === 1) commands.push({ kind: 'line', values: [radius + 0.01, radius] })
  return {
    left, top, width, height,
    source: { kind: 'custom', geometry: {
      adjustments: [], guides: [{ ...FREEHAND_GEOMETRY_GUIDE }], handles: [], connections: [],
      textRect: { left: 'l', top: 't', right: 'r', bottom: 'b' },
      paths: [{ width, height, commands, fill: 'none', stroke: true, extrusion: false }],
    } },
    shapeData: { version: 1, fill: { kind: 'none' }, stroke: {
      fill: { kind: 'solid', color: style.color, opacity: style.tool === 'highlighter' ? 0.38 : 1 },
      width: style.width, join: 'round', cap: 'round',
    } },
  }
}
