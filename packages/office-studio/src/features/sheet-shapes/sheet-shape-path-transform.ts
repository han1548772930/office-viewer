import type { DrawingAffineMatrix } from '../../domain/drawing-affine.ts'
import { drawingAffinePoint } from '../../domain/drawing-affine.ts'
import type { SheetShapeResolvedCommand, SheetShapeResolvedGeometry } from './sheet-shape-geometry.ts'

/** Cubic arc segments are bounded to 22.5° (max 16 per full ellipse). This
 * controls approximation error before an arbitrary affine shear/rotation.
 * The original arc and author geometry remain in the persisted shape. */
export function sheetShapePathToCubics(commands: readonly SheetShapeResolvedCommand[]): SheetShapeResolvedCommand[] {
  const result: SheetShapeResolvedCommand[] = []
  for (const command of commands) {
    if (command.kind !== 'arc') { result.push({ ...command }); continue }
    let sweep = command.end - command.start
    if (command.anticlockwise && sweep > 0) sweep -= Math.PI * 2
    if (!command.anticlockwise && sweep < 0) sweep += Math.PI * 2
    const count = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 8))), step = sweep / count
    for (let index = 0; index < count; index++) {
      const start = command.start + index * step, end = start + step, factor = 4 / 3 * Math.tan(step / 4),
        x0 = command.cx + command.rx * Math.cos(start), y0 = command.cy + command.ry * Math.sin(start),
        x = command.cx + command.rx * Math.cos(end), y = command.cy + command.ry * Math.sin(end)
      result.push({ kind: 'cubic', x1: x0 - factor * command.rx * Math.sin(start), y1: y0 + factor * command.ry * Math.cos(start),
        x2: x + factor * command.rx * Math.sin(end), y2: y - factor * command.ry * Math.cos(end), x, y })
    }
  }
  return result
}
/** Export-only numeric projection. No author fields, history or source guides
 * change. Text remains a transformed quad so a writer can retain native text. */
export function transformSheetShapeGeometry(geometry: SheetShapeResolvedGeometry, matrix: DrawingAffineMatrix): {
  paths: SheetShapeResolvedGeometry['paths']; textQuad: Array<{ x: number; y: number }>
} {
  const point = (x: number, y: number) => drawingAffinePoint(matrix, x, y), rect = geometry.textRect
  return { paths: geometry.paths.map(path => ({ ...path, commands: sheetShapePathToCubics(path.commands).map(command => {
    if (command.kind === 'close') return command
    if (command.kind === 'move' || command.kind === 'line') return { ...command, ...point(command.x, command.y) }
    if (command.kind === 'quadratic') { const control = point(command.x1, command.y1); return { kind: 'quadratic' as const, x1: control.x, y1: control.y, ...point(command.x, command.y) } }
    if (command.kind === 'cubic') { const first = point(command.x1, command.y1), second = point(command.x2, command.y2); return { kind: 'cubic' as const, x1: first.x, y1: first.y, x2: second.x, y2: second.y, ...point(command.x, command.y) } }
    // All arcs were converted before projection.
    throw new Error('SHEET_SHAPE_ARC_PROJECTION')
  }) })), textQuad: [point(rect.left, rect.top), point(rect.left + rect.width, rect.top), point(rect.left + rect.width, rect.top + rect.height), point(rect.left, rect.top + rect.height)] }
}
