import type { ChartLineOptions, ChartModel, ChartSemanticOptions, ChartSeriesOptions } from '../../domain/model'
import { validateChartOptions } from './chart-option-validation'
import { chartNamedSeriesStyle } from './chart-series-selector'
import { isChartLinearGradient } from './chart-color'
export { validateChartOptions, validateChartPalette, validateChartAxis, validateChartFont } from './chart-option-validation'

const DEFAULT_COLORS = ['#2563eb', '#dc2626', '#059669', '#d97706', '#7c3aed', '#0891b2']

export function cloneChartOptions(options: ChartSemanticOptions | undefined): ChartSemanticOptions | undefined {
  if (options === undefined) return undefined
  validateChartOptions(options)
  return cloneOptionValue(options) as ChartSemanticOptions
}

/** Omitted groups are retained. Collections and normalized plot rectangles replace atomically. */
export function mergeChartOptions(current: ChartSemanticOptions | undefined, patch: ChartSemanticOptions | undefined): ChartSemanticOptions | undefined {
  if (patch === undefined) return cloneChartOptions(current)
  validateChartOptions(patch, { partial: true })
  const merged: ChartSemanticOptions = { ...cloneChartOptions(current), ...cloneOptionValue(patch) as ChartSemanticOptions }
  for (const key of ['appearance', 'titleStyle', 'subtitleStyle', 'allSeriesStyle', 'axisPointer', 'rightYAxis', 'rightXAxis', 'depthAxis', 'mapping', 'threeD', 'bar', 'area', 'pie', 'radar', 'bubble', 'funnel', 'relation', 'waterfall', 'pareto', 'histogram', 'boxplot', 'candlestick', 'heatmap', 'treemap', 'sunburst', 'gauge', 'chord', 'wordCloud', 'aggregation'] as const) {
    if (current?.[key] && patch[key]) Object.assign(merged, { [key]: mergeOptionGroup(current[key], patch[key]) })
  }
  // A shape edit or reset clears the old switch. A legacy switch-only edit
  // deliberately resumes legacy area-only behavior rather than being ignored.
  if (patch.area && Object.hasOwn(patch.area, 'lineStyle')) delete merged.area?.smooth
  else if (patch.area && Object.hasOwn(patch.area, 'smooth')) delete merged.area?.lineStyle
  // Count and Width are mutually exclusive authored variants. Changing the
  // mode replaces its entire configuration rather than retaining the old arm.
  if (patch.histogram && Object.hasOwn(patch.histogram, 'binning')) merged.histogram = { ...merged.histogram,
    binning: patch.histogram.binning === undefined ? undefined : { ...patch.histogram.binning } }
  // Switching to stacked clears the arrangement-only authoring collection.
  // An explicitly supplied nonempty collection still fails validation, and
  // existing stacked charts cannot accept new roles through a partial patch.
  if (patch.waterfall?.stackType === 'stacked' && current?.waterfall?.stackType !== 'stacked'
    && !Object.hasOwn(patch.waterfall, 'pointRoles')) delete merged.waterfall?.pointRoles
  return cloneChartOptions(merged)
}

export function cloneOptionValue(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(cloneOptionValue)
  if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, cloneOptionValue(entry)]))
  return value
}

/** Explicit undefined clears a property; collections replace rather than merging by array position. */
function mergeOptionGroup(current: unknown, patch: unknown): unknown {
  if (!patch || typeof patch !== 'object' || Array.isArray(patch) || !current || typeof current !== 'object' || Array.isArray(current)) return cloneOptionValue(patch)
  const merged: Record<string, unknown> = { ...current, ...patch }
  for (const [key, value] of Object.entries(patch)) if (key !== 'fillPattern' && key !== 'backgroundColor'
    && value && typeof value === 'object' && !Array.isArray(value) && !isChartLinearGradient(value)) merged[key] = mergeOptionGroup(Reflect.get(current, key), value)
  return merged
}

export function chartPalette(chart: Pick<ChartModel, 'palette'>, fallback: readonly string[] = DEFAULT_COLORS): string[] {
  return [...(chart.palette?.length ? chart.palette : fallback.length ? fallback : DEFAULT_COLORS)]
}

export function chartSeriesStyle(chart: Pick<ChartModel, 'options'>, field: number, index: number, palette: readonly string[] = DEFAULT_COLORS, sourceName?: string): ChartSeriesOptions {
  const shared = chart.options?.allSeriesStyle, specific = chart.options?.series?.[field], named = chartNamedSeriesStyle(chart.options, sourceName)
  return {
    color: palette[index % palette.length],
    ...definedChartStyleFields(shared), ...definedChartStyleFields(specific), ...definedChartStyleFields(named),
    border: { ...definedChartStyleFields(shared?.border), ...definedChartStyleFields(specific?.border), ...definedChartStyleFields(named?.border) },
    point: mergeChartPointStyles(shared?.point, specific?.point, named?.point),
    label: { ...definedChartStyleFields(shared?.label), ...definedChartStyleFields(specific?.label), ...definedChartStyleFields(named?.label) },
    dataPoints: mergeChartSeriesDataPoints(shared?.dataPoints, specific?.dataPoints, named?.dataPoints),
    waterfallStyles: mergeChartWaterfallStyles(shared?.waterfallStyles, specific?.waterfallStyles, named?.waterfallStyles),
  }
}

/** Mark outlines can inherit a series line, then override its width independently. */
export function chartMarkerBorder(style: ChartSeriesOptions): ChartLineOptions | undefined {
  if (!style.border && !style.point?.border) return undefined
  return { ...definedChartStyleFields(style.border), ...definedChartStyleFields(style.point?.border) }
}

function mergeChartPointStyles(...styles: Array<ChartSeriesOptions['point']>): NonNullable<ChartSeriesOptions['point']> {
  const result: NonNullable<ChartSeriesOptions['point']> = Object.assign({}, ...styles.map(definedChartStyleFields))
  if (styles.some(style => style?.border !== undefined)) result.border = Object.assign({}, ...styles.map(style => definedChartStyleFields(style?.border)))
  return result
}

function mergeChartWaterfallStyles(...groups: Array<ChartSeriesOptions['waterfallStyles']>): ChartSeriesOptions['waterfallStyles'] {
  let result: ChartSeriesOptions['waterfallStyles']
  for (const group of groups) for (const target of ['positive', 'negative', 'subtotal'] as const) {
    const style = group?.[target]
    if (style === undefined) continue
    const previous = result?.[target]
    ;(result ??= {})[target] = { ...definedChartStyleFields(previous), ...definedChartStyleFields(style),
      border: { ...definedChartStyleFields(previous?.border), ...definedChartStyleFields(style.border) },
      point: mergeChartPointStyles(previous?.point, style.point),
      label: { ...definedChartStyleFields(previous?.label), ...definedChartStyleFields(style.label) },
      dataPoints: mergeChartSeriesDataPoints(previous?.dataPoints, style.dataPoints) }
  }
  return result
}

export function chartSeriesColorIsAuthored(chart: Pick<ChartModel, 'options'>, field: number, sourceName?: string): boolean {
  return chartNamedSeriesStyle(chart.options, sourceName)?.color !== undefined || chart.options?.series?.[field]?.color !== undefined
    || chart.options?.allSeriesStyle?.color !== undefined
}

function mergeChartSeriesDataPoints(...groups: Array<ChartSeriesOptions['dataPoints']>): ChartSeriesOptions['dataPoints'] {
  const layers = groups.filter(group => group !== undefined)
  if (layers.length < 2) return layers[0]
  let result: ChartSeriesOptions['dataPoints']
  for (const group of layers) for (const [key, point] of Object.entries(group ?? {})) {
    if (point === undefined) continue
    const index = Number(key), previous = result?.[index]
    ;(result ??= {})[index] = { ...definedChartStyleFields(previous), ...definedChartStyleFields(point),
      border: { ...definedChartStyleFields(previous?.border), ...definedChartStyleFields(point.border) } }
  }
  return result
}

/** A cleared per-field override resumes inheritance instead of erasing the inherited value. */
export function definedChartStyleFields<T extends object>(style: T | undefined): Partial<T> {
  const defined: Partial<T> = {}
  for (const [key, value] of Object.entries(style ?? {})) if (value !== undefined) Object.assign(defined, { [key]: value })
  return defined
}

