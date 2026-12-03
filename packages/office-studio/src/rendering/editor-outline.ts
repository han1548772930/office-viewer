import type { LineCommand, RectCommand, RenderRect } from './contracts.ts'

type Point = { x: number; y: number }

/** Preserve rotated/sheared polygons as authored; only a true screen-aligned
 * quadrilateral can use the gap-free, device-pixel rectangle stroke. */
export function axisAlignedOutlineBounds(points: readonly Point[]): RenderRect | undefined {
  if (points.length !== 4) return
  const [a, b, c, d] = points as readonly [Point, Point, Point, Point]
  const horizontalFirst = a.y === b.y && b.x === c.x && c.y === d.y && d.x === a.x
  const verticalFirst = a.x === b.x && b.y === c.y && c.x === d.x && d.y === a.y
  if (!horizontalFirst && !verticalFirst) return
  const width = Math.abs(c.x - a.x), height = Math.abs(c.y - a.y)
  if (width > 0 && height > 0) return { x: Math.min(a.x, c.x), y: Math.min(a.y, c.y), width, height }
}

/** Caret boxes are anchored at their left edge; use the same stroke geometry without moving the logical caret. */
export function editorCaretCommand(bounds: RenderRect, width: number, color: string, clip?: RenderRect): LineCommand {
  const x = bounds.x + width / 2
  return { kind: 'line', x1: x, x2: x, y1: bounds.y, y2: bounds.y + bounds.height, color, width, pixelSnap: true, clip }
}

export function editorOutlineCommands(points: readonly Point[], color: string, width: number, clip?: RenderRect): Array<RectCommand | LineCommand> {
  const bounds = axisAlignedOutlineBounds(points)
  if (bounds) return [{ kind: 'rect', ...bounds, fill: 'transparent', stroke: color, strokeWidth: width, pixelSnap: true, clip }]
  return points.map((point, index) => {
    const next = points[(index + 1) % points.length]!
    return { kind: 'line', x1: point.x, y1: point.y, x2: next.x, y2: next.y, color, width, clip }
  })
}
