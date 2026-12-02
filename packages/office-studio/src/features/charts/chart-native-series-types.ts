import type { ChartSeriesOptions } from '../../domain/model.ts'

export const CHART_CARTESIAN_SERIES_TYPES = [
  'column', 'columnStacked', 'columnPercentStacked', 'column3D', 'columnStacked3D', 'columnPercentStacked3D',
  'bar-horizontal', 'barStacked', 'barPercentStacked', 'bar3D', 'barStacked3D', 'barPercentStacked3D',
  'line', 'lineStacked', 'linePercentStacked', 'line3D',
  'area', 'areaStacked', 'areaPercentStacked', 'area3D', 'areaStacked3D', 'areaPercentStacked3D', 'scatter',
] as const satisfies readonly NonNullable<ChartSeriesOptions['type']>[]

export function isChartCartesianSeriesType(value: unknown): value is NonNullable<ChartSeriesOptions['type']> {
  return typeof value === 'string' && (CHART_CARTESIAN_SERIES_TYPES as readonly string[]).includes(value)
}

export function chartStatisticMatches(config: { seriesIndex: number; seriesName?: string },
  series: { field: number; name: string; sourceName?: string }): boolean {
  return series.field === config.seriesIndex && (config.seriesName === undefined || config.seriesName === (series.sourceName ?? series.name))
}
