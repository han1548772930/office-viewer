import type { ChartRenderInput } from '../../domain/chart-render.ts'
import type { ChartAxisOptions } from '../../domain/model.ts'
import { chartSeriesKind } from './chart-derived.ts'
import { chartSeriesStyle } from './chart-options.ts'
import { resolveChartType } from './chart-catalog.ts'

export interface ChartXAxisSeries { field: number; name: string; sourceName?: string }
export interface ChartXAxisSelection { numeric: boolean; secondaryNumeric: boolean; secondary: boolean[]; axes: ChartAxisOptions[] }

/** Mixed category/XY plots own distinct horizontal axes even when their Y
 * axes are shared. Ordinary secondary XY series use the secondary pair. */
export function chartXAxisSelection(chart: Pick<ChartRenderInput, 'type' | 'options' | 'xAxis'>, series: readonly ChartXAxisSeries[]): ChartXAxisSelection {
  const kinds = series.map((source, index) => chartSeriesKind(chart, source.field, index, source.sourceName ?? source.name))
  const descriptor = resolveChartType(chart.type), dates = Boolean(chart.options?.mapping?.useDateAxis)
  const mixed = !dates && chart.type === 'combination' && kinds.some(kind => kind.type === 'scatter') && kinds.some(kind => kind.type !== 'scatter')
  const numeric = dates || descriptor.dataShape === 'xy' || descriptor.dataShape === 'bubble'
    || chart.type === 'combination' && kinds[0]?.type === 'scatter'
  const secondary = series.map((source, index) => mixed ? (kinds[index]!.type === 'scatter') !== numeric
    : Boolean(chartSeriesStyle(chart, source.field, index, undefined, source.sourceName ?? source.name).rightAxis && (numeric || chart.options?.rightXAxis)))
  return { numeric, secondaryNumeric: mixed ? !numeric : numeric, secondary,
    axes: secondary.map(value => value ? chart.options?.rightXAxis ?? { scaleType: 'linear' } : chart.xAxis) }
}
