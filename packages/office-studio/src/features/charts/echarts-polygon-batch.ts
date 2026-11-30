import { graphic } from 'echarts/core'
import type { DrawCommand, PolygonCommand } from '../../rendering/contracts'
import { chartCanvasCommandElement } from './chart-element-interaction'

export const CHART_POLYGON_BATCH_TYPE = 'officePolygonBatch'
export interface ChartGraphicCommandBatch { command: DrawCommand; index: number; polygons?: Array<Array<[number, number]>> }

/** Keep paint order, clipping and author hit identity. A patterned mark can
 * contain thousands of disjoint polygons; one native path avoids ECharts'
 * quadratic element-ID matching without rasterizing the editable mark. */
export function chartGraphicCommandBatches(commands: readonly DrawCommand[]): ChartGraphicCommandBatch[] {
  const result: ChartGraphicCommandBatch[] = []
  let start = 0
  const key = (command: PolygonCommand): string => JSON.stringify([command.fill, command.clip, chartCanvasCommandElement(command)])
  while (start < commands.length) {
    const command = commands[start]!
    let end = start + 1
    if (command.kind === 'polygon') {
      const signature = key(command)
      while (end < commands.length && end - start < 32_768) {
        const next = commands[end]!
        if (next.kind !== 'polygon' || key(next) !== signature) break
        end++
      }
      if (end - start >= 16) {
        const polygons: Array<Array<[number, number]>> = []
        for (let index = start; index < end; index++) {
          const polygon = commands[index] as PolygonCommand
          polygons.push(polygon.points.map(point => [point.x, point.y]))
        }
        result.push({ command, index: start, polygons }); start = end; continue
      }
    }
    result.push({ command, index: start }); start++
  }
  return result
}

let registered = false
export function registerChartPolygonBatch(): void {
  if (registered) return
  registered = true
  graphic.registerShape(CHART_POLYGON_BATCH_TYPE, graphic.extendShape({
    shape: { polygons: [] },
    buildPath(context, shape) {
      const polygons: ReadonlyArray<ReadonlyArray<readonly [number, number]>> = shape.polygons
      for (const polygon of polygons) {
        const first = polygon[0]
        if (!first) continue
        context.moveTo(first[0], first[1])
        for (let index = 1; index < polygon.length; index++) context.lineTo(polygon[index]![0], polygon[index]![1])
        context.closePath()
      }
    },
  }))
}
