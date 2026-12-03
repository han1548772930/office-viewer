import type { ChartModel } from '../../domain/model.ts'
import { chartDrawingWorldBounds } from './chart-drawing-affine.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'
import { drawingAffineFrame } from '../../domain/drawing-affine.ts'

export interface ChartSheetPageLayout {
  originX: number
  originY: number
  paddingX: number
  paddingY: number
  width: number
  height: number
}

/** Matches ChartSheetRenderService: fit the complete page with eight screen pixels below it. */
export function chartSheetFitRatio(chart: ChartModel, width: number, height: number): number | undefined {
  const page = chartDrawingWorldBounds(chart)
  if (![width, height, page.width, page.height].every(Number.isFinite)
    || width <= 0 || height <= 8 || page.width <= 0 || page.height <= 0) return undefined
  return Math.min(width / page.width, (height - 8) / page.height)
}

export function chartSheetPageLayout(chart: ChartModel, width: number, height: number, zoom: number): ChartSheetPageLayout {
  const page = chartDrawingWorldBounds(chart)
  if (![width, height, zoom, page.left, page.top, page.width, page.height].every(Number.isFinite)
    || zoom <= 0 || page.width <= 0 || page.height <= 0) throw new RangeError('图表工作表页面尺寸无效。')
  return { originX: page.left - GRID_HEADER_WIDTH, originY: page.top - GRID_HEADER_HEIGHT,
    paddingX: Math.max(0, (width - page.width * zoom) / 2), paddingY: Math.max(0, (height - page.height * zoom) / 2),
    width: page.width, height: page.height }
}

/** Keep a child inside the page while retaining its rotation, shear and source-data identity. */
export function fitChartSheetChild(chart: ChartModel, primary: ChartModel): void {
  const bounds = chartDrawingWorldBounds(chart), page = chartDrawingWorldBounds(primary)
  if (![bounds.width, bounds.height, page.width, page.height].every(value => Number.isFinite(value) && value > 0)) {
    throw new RangeError('图表工作表对象尺寸无效。')
  }
  const scale = Math.min(1, page.width / bounds.width, page.height / bounds.height)
  const width = bounds.width * scale, height = bounds.height * scale
  const left = Math.max(page.left, Math.min(bounds.left, page.left + page.width - width))
  const top = Math.max(page.top, Math.min(bounds.top, page.top + page.height - height))
  if (scale === 1 && left === bounds.left && top === bounds.top) return
  if (chart.drawingGeometry) {
    const previous = chart.drawingGeometry
    chart.drawingGeometry = { width: previous.width * scale, height: previous.height * scale,
      matrix: { ...previous.matrix,
        e: left - GRID_HEADER_WIDTH - (bounds.left - GRID_HEADER_WIDTH - previous.matrix.e) * scale,
        f: top - GRID_HEADER_HEIGHT - (bounds.top - GRID_HEADER_HEIGHT - previous.matrix.f) * scale } }
    const frame = drawingAffineFrame(chart.drawingGeometry)
    chart.position = { x: frame.left + GRID_HEADER_WIDTH, y: frame.top + GRID_HEADER_HEIGHT }
  } else {
    chart.position = { x: left, y: top }
    chart.size = { width, height }
  }
}
