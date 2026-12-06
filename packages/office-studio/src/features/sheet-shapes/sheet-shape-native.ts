import type { SheetDrawingAffineGeometry } from '../../domain/sheet-drawings.ts'
import type { ShapeRenderInput, SheetShapePresetGeometry } from '../../domain/sheet-shapes.ts'
import { drawingAffineBounds, drawingAffinePoint } from '../../domain/drawing-affine.ts'
import { sheetShapeGeometry } from './sheet-shape-geometry.ts'
import { transformSheetShapeGeometry } from './sheet-shape-path-transform.ts'
import { parseSheetShapeSvgPath } from './sheet-shape-svg.ts'
import { SheetShapeError } from './sheet-shape-model.ts'
import { FREEHAND_GEOMETRY_GUIDE, isFreehandGeometry } from '../drawing-groups/freehand-stroke.ts'

export interface SheetShapeNativeDiagnostic { code: string; message: string; shapeId: string; feature: 'text-affine' | 'adjustment-program' | 'curve-approximation' }
/** Export adapter fields only. These must never enter a domain snapshot or
 * overwrite the exact source/geometry retained by native fingerprint metadata. */
export interface SheetShapeNativeProjection {
  officeShapeGeometry?: SheetShapePresetGeometry
  officeShapeTransform?: SheetDrawingAffineGeometry
  officeShapeDiagnostics?: SheetShapeNativeDiagnostic[]
}
export function prepareSheetShapeNativeGeometry(shape: ShapeRenderInput): SheetShapeNativeProjection {
  const { matrix } = shape.geometry, first = Math.hypot(matrix.a, matrix.b), second = Math.hypot(matrix.c, matrix.d), shear = Math.abs(matrix.a * matrix.c + matrix.b * matrix.d) > 1e-9 * first * second
  if (!shear && shape.source.kind !== 'custom') return shape.source.kind === 'path' ? { officeShapeGeometry: parseSheetShapeSvgPath(shape.source.path, shape.source.viewBox) } : {}
  const resolved = sheetShapeGeometry(shape)
  if (!resolved) return {}
  const bounds = shear ? drawingAffineBounds(shape.geometry) : { left: 0, top: 0, width: shape.geometry.width, height: shape.geometry.height }
  if (bounds.width <= 0 || bounds.height <= 0 || bounds.width > 100000 || bounds.height > 100000) throw new SheetShapeError('SHEET_SHAPE_NATIVE_LIMIT', '剪切形状的原生投影超过尺寸预算。')
  const translation = shear ? { ...matrix, e: matrix.e - bounds.left, f: matrix.f - bounds.top } : { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }, projected = transformSheetShapeGeometry(resolved, translation), rect = projected.textQuad,
    left = Math.min(...rect.map(point => point.x)), top = Math.min(...rect.map(point => point.y)), right = Math.max(...rect.map(point => point.x)), bottom = Math.max(...rect.map(point => point.y)), diagnostics: SheetShapeNativeDiagnostic[] = []
  const hasArc = resolved.paths.some(path => path.commands.some(command => command.kind === 'arc'))
  if (hasArc) diagnostics.push({ code: 'SHEET_SHAPE_NATIVE_CURVE_APPROXIMATION', shapeId: shape.id, feature: 'curve-approximation', message: '任意仿射椭圆弧已按不大于22.5度分段转换为三次曲线；精确原弧和矩阵保留在作者来源中。' })
  if (shear && shape.shapeData?.text?.text) diagnostics.push({ code: 'SHEET_SHAPE_NATIVE_TEXT_AFFINE_UNMAPPED', shapeId: shape.id, feature: 'text-affine', message: 'Office原生文字框不能完整表达当前文字剪切；原生文字保持可编辑并使用投影边界，精确文字矩阵保留在作者来源中。' })
  if (resolved.handles.length) diagnostics.push({ code: 'SHEET_SHAPE_NATIVE_ADJUSTMENT_PROGRAM_PROJECTED', shapeId: shape.id, feature: 'adjustment-program', message: '剪切形状的原生几何已展开为可编辑自由路径；原参数guide和调整柄保留在作者来源中。' })
  const geometry: SheetShapePresetGeometry = { adjustments: [],
    guides: isFreehandGeometry(shape.source) ? [{ ...FREEHAND_GEOMETRY_GUIDE }] : [], handles: [],
    connections: resolved.connections.map(site => { const angle = site.angle * Math.PI / 180, x = matrix.a * Math.cos(angle) + matrix.c * Math.sin(angle), y = matrix.b * Math.cos(angle) + matrix.d * Math.sin(angle); return { ...drawingAffinePoint(translation, site.x, site.y), angle: Math.atan2(y, x) * 10800000 / Math.PI } }),
    textRect: { left, top, right, bottom }, paths: projected.paths.map(path => ({ width: bounds.width, height: bounds.height, fill: path.fill, stroke: path.stroke, extrusion: path.extrusion, commands: path.commands.map(command => {
      switch (command.kind) {
        case 'move': case 'line': return { kind: command.kind, values: [command.x, command.y] }
        case 'cubic': return { kind: command.kind, values: [command.x1, command.y1, command.x2, command.y2, command.x, command.y] }
        case 'quadratic': return { kind: command.kind, values: [command.x1, command.y1, command.x, command.y] }
        case 'close': return { kind: command.kind, values: [] }
        default: throw new SheetShapeError('SHEET_SHAPE_NATIVE_ARC', '仿射路径中存在未展开的椭圆弧。')
      }
    }) })) }
  return { officeShapeGeometry: geometry, ...(shear ? { officeShapeTransform: { width: bounds.width, height: bounds.height, matrix: { a: 1, b: 0, c: 0, d: 1, e: bounds.left, f: bounds.top } } } : {}),
    ...(diagnostics.length ? { officeShapeDiagnostics: diagnostics } : {}) }
}
