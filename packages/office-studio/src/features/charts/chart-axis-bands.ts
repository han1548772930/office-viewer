import type { ChartAxisOptions, ChartLineOptions } from '../../domain/model'
import type { DrawCommand, RenderRect } from '../../rendering/contracts'
import { chartColorOpacity } from './chart-geometry'

/** One line color per physical tick; an explicit scalar retains precedence. */
export function chartAxisGridLine(axis: ChartAxisOptions, index: number): ChartLineOptions | undefined {
  const line = axis.gridLine, colors = line?.colors
  return line?.color !== undefined || !colors?.length ? line : { ...line, color: colors[index % colors.length] }
}
export function chartAxisBandBoundaries(positions: readonly number[]): number[] {
  return [...new Set([0, ...positions.filter(value => Number.isFinite(value) && value > 0 && value < 1), 1])].sort((a, b) => a - b)
}
/** Physical bands are shared by Cartesian rectangles and projected 3D planes. */
export function chartAxisBands(axis: Pick<ChartAxisOptions, 'splitArea'>, positions: readonly number[]): { start: number; end: number; fill: string }[] {
  const source = axis.splitArea, colors = source?.colors
  if (!source?.visible || !colors?.length || source.opacity === 0) return []
  const boundaries = chartAxisBandBoundaries(positions)
  return boundaries.slice(0, -1).map((start, index) => ({ start, end: boundaries[index + 1]!,
    fill: chartColorOpacity(colors[index % colors.length]!, source.opacity ?? 1) }))
}
/** Bands are clipped to the same plot as content and never alter layout/data. */
export function chartAxisSplitAreas(axis: ChartAxisOptions, positions: readonly number[], plot: RenderRect, dimension: 'x' | 'y'): DrawCommand[] {
  const commands: DrawCommand[] = []
  for (const { start, end, fill } of chartAxisBands(axis, positions)) {
    const rect = dimension === 'x' ? { x: plot.x + start * plot.width, y: plot.y, width: (end - start) * plot.width, height: plot.height }
      : { x: plot.x, y: plot.y + start * plot.height, width: plot.width, height: (end - start) * plot.height }
    commands.push({ kind: 'rect', ...rect, fill, clip: plot })
  }
  return commands
}
