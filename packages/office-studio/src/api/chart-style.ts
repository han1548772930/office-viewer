import type { ChartAxisOptions, ChartAxisPointerOptions, ChartModel, ChartImageResource, ChartPlotAreaOptions, ChartParetoBarStyleOptions, ChartParetoLineStyleOptions, ChartSemanticOptions, ChartAreaLineStyle, ChartInvalidValueStrategy, ChartSeriesOptions, ChartSeriesSelector, ChartWaterfallConnectorOptions, ChartWaterfallSeriesStyle, ChartWaterfallStackType, ChartBubbleMappingOptions, ChartCandlestickCloseMarkerOptions, ChartCandlestickHighLowLineOptions, ChartCandlestickMappingOptions, ChartCandlestickStateStyleOptions, ChartTreemapOptions, ChartTreemapLabelOptions, ChartSunburstLabelOptions, ChartSunburstCenterLabelOptions, ChartChordMapping, ChartChordLayoutOptions, ChartChordNodeOptions, ChartChordLabelOptions, ChartChordRibbonOptions, ChartChordEmphasisOptions, ChartTrendlineOptions, ChartErrorBarOptions, ChartGaugeOptions, ChartGaugeMode, ChartGaugeScaleOptions, ChartGaugeAnglesOptions, ChartGaugeRangeOptions, ChartGaugeAxisLineOptions, ChartGaugeAxisTickOptions, ChartGaugeSplitLineOptions, ChartGaugeAxisLabelOptions, ChartGaugePointerOptions, ChartGaugeAnchorOptions, ChartGaugeProgressOptions, ChartGaugeTitleOptions, ChartGaugeDetailOptions, ChartGaugeNullablePatch, ChartGaugeTicksPatch, ChartNullablePatch, ChartRadarOptions, ChartRadarShape, ChartWordCloudShape, ChartPointShape, ChartRelationLayout, ChartRelationForceOptions, ChartRadarAxisLabelOptions, ChartType } from '../domain/model'
import { cloneChartOptions, cloneOptionValue, mergeChartOptions, validateChartOptions } from '../features/charts/chart-options'
import { CHART_INVALID_VALUE_STRATEGY_DEFAULT, chartAreaLineStylePatch, chartAreaLineStyleValue, chartInvalidValueStrategyValue, resolveChartAreaLineStyle } from '../features/charts/chart-line-and-area'
import { resolveChartType } from '../features/charts/chart-catalog'
import { convertChartType } from '../features/charts/chart-type-conversion'
import { chartGaugeNullableValues, chartGaugeRangesOptions, chartGaugeTicksOptions, patchChartGaugeOptions } from '../features/charts/chart-gauge-api'
import { assertChartCandlestickType, chartCandleWidth, chartCandlestickFields, chartCandlestickStateStyleValues, chartCandlestickHighLowLineValues, chartCandlestickCloseMarkerValues } from '../features/charts/chart-candlestick-api'
import { assertChartHistogramType, isChartHistogramAuthoredNumber } from '../features/charts/chart-histogram-api'
import { assertChartTreemapType, chartTreemapHierarchyFields, chartTreemapValueField, chartTreemapParentLabelLayout, chartTreemapLabelValues } from '../features/charts/chart-treemap-api'
import { assertChartSunburstType, chartSunburstHierarchyFields, chartSunburstValueField, chartSunburstLabelValues, chartSunburstCenterLabelValues } from '../features/charts/chart-sunburst-api'
import { assertChartChordType, chartChordMappingValues, chartChordLayoutPatch, chartChordNodeValues, chartChordLabelValues, chartChordRibbonPatch, chartChordEmphasisValues } from '../features/charts/chart-chord-api'
import { chartGaugePresetOptions, type ChartGaugePreset } from '../features/charts/chart-gauge'
import { patchChartRadarOptions } from '../features/charts/chart-radar'
import { assertChartWordCloudType, chartWordCloudShape, chartWordCloudMaskImageId, chartWordCloudRepeat } from '../features/charts/chart-word-cloud'
import { normalizeChartImageResource } from '../features/charts/chart-image-resources'
import { assertChartRelationType, chartRelationLayoutValue, chartRelationBoolean, chartRelationForce, chartRelationNodeShape } from '../features/charts/chart-relation'
import { assertChartWaterfallType, chartWaterfallConnectorValues, patchChartWaterfallStyle } from '../features/charts/chart-waterfall'
import { assertChartParetoType, chartParetoBarStyleValues, chartParetoLineStyleValues } from '../features/charts/chart-pareto'
import { assertChartHeatmapType, chartHeatmapVisualMapType, chartHeatmapValueRange, chartHeatmapCellLabelValues, chartHeatmapValueUnit, type ChartHeatmapVisualMapType, type ChartHeatmapLabelOptions } from '../features/charts/chart-heatmap-api'
import { chartCartesianAxisPatch, chartAxisPointerValues, chartSeriesStyleValues, clearChartAllSeriesStyle, clearChartAxis, clearChartAxisPointer, clearChartSeriesStyle, patchChartSeriesOverride, type ChartAllSeriesStyleTarget, type ChartAxisTarget, type ChartAxisPointerTarget, type ChartSeriesClearTarget } from '../features/charts/chart-cartesian-api'
import { chartSeriesOverride, validateChartSeriesSelector } from '../features/charts/chart-series-selector'
import { validateChartPlotArea } from '../features/charts/chart-plot-area'
import { validateChartGradientAuthoring, validateChartGradientSeriesPatch } from '../features/charts/chart-gradient'
import { describeChartConfiguration, type ChartDescription, type ChartDescriptionContext } from '../features/charts/chart-description'
import { randomId } from './model-utils'
import { defaultChartLegend, type ChartConfig } from '../features/charts/chart-engine'
import { chartLegendPatch, type ChartLegendSpec } from '../features/charts/chart-legend'
import { chartTitlePatch, type ChartTitleSpec, type ChartSubtitleSpec } from '../features/charts/chart-titles'

export type ChartStyleDraft = Pick<ChartConfig, 'type' | 'title' | 'subtitle' | 'theme' | 'palette' | 'options' | 'legend' | 'categoryField' | 'valueFields' | 'seriesToCategory' | 'xAxis' | 'yAxis'>
/** Shared draft editing, with placement and data owned by each host. */
export class ChartStyleBuilder<T extends ChartStyleDraft = ChartStyleDraft> {
  protected value: T
  private readonly descriptionId = randomId('chart-draft')

  constructor(value: T) { this.value = value }

  setType(type: ChartType): this { this.value = convertChartType(this.value, type); return this }
  setCategoryField(index: number): this {
    const mapping = this.value.options?.mapping
    const options = this.value.type === 'gauge' && mapping?.gauge
      ? mergeChartOptions(this.value.options, { mapping: { ...mapping, gauge: { ...mapping.gauge, labelIndex: index } } }) : this.value.options
    this.value = { ...this.value, categoryField: index, options }; return this
  }
  setValueFields(fields: number[]): this {
    if (this.value.type === 'gauge') {
      if (!Array.isArray(fields) || fields.length !== 1) throw new RangeError('仪表仅支持一个数值字段。')
      validateChartSeriesField(fields[0]!)
      if (this.value.options?.mapping?.gauge) return this.setGaugeValueField(fields[0]!)
    }
    this.value = { ...this.value, valueFields: [...fields] }; return this
  }
  setSeriesToCategory(mapping: Record<number, number[]>): this {
    this.value = { ...this.value, seriesToCategory: Object.fromEntries(Object.entries(mapping).map(([field, categories]) => [field, [...categories]])) }
    return this
  }
  setTitle(title: ChartTitleSpec | undefined): this { const patch = chartTitlePatch(title); this.value = { ...this.value, ...patch, options: mergeChartOptions(this.value.options, patch.options) }; return this }
  clearTitle(): this { return this.setTitle(undefined) }
  setSubtitle(subtitle: ChartSubtitleSpec | undefined): this { const patch = chartTitlePatch(subtitle, 'subtitle'); this.value = { ...this.value, ...patch, options: mergeChartOptions(this.value.options, patch.options) }; return this }
  clearSubtitle(): this { return this.setSubtitle(undefined) }
  setPalette(palette: readonly string[]): this { this.value = { ...this.value, palette: [...palette] }; return this }
  setTheme(theme: string): this {
    if (typeof theme !== 'string' || !theme.trim() || theme.length > 4096) throw new TypeError('图表主题名称无效。')
    this.value = { ...this.value, theme }; return this
  }
  getTheme(): string | undefined { return this.value.theme }
  setOptions(options: ChartSemanticOptions): this {
    const next = mergeChartOptions(this.value.options, options)
    validateChartGradientAuthoring(this.value.type, next, this.value.options)
    this.value = { ...this.value, options: next }; return this
  }
  setOption<K extends keyof ChartSemanticOptions>(key: K, value: ChartSemanticOptions[K]): this { return this.setOptions(chartOptionPatch(key, value)) }
  setAreaLineStyle(value: ChartAreaLineStyle): this { return this.setOptions(chartAreaLineStylePatch(this.value.type, chartAreaLineStyleValue(value))) }
  clearAreaLineStyle(): this { return this.setOptions(chartAreaLineStylePatch(this.value.type, undefined)) }
  setInvalidValueStrategy(value: ChartInvalidValueStrategy): this { return this.setOption('invalidValueStrategy', chartInvalidValueStrategyValue(value)) }
  resetInvalidValueStrategy(): this { return this.setOption('invalidValueStrategy', undefined) }
  setAutoGradientFill(value: boolean): this { validateChartAutomaticGradientValue(value); return this.setOption('autoGradientFill', value) }
  resetAutoGradientFill(): this { return this.setOption('autoGradientFill', undefined) }
  /** Local convenience for the upstream plotArea configuration property. */
  setPlotArea(value: ChartPlotAreaOptions): this { validateChartPlotArea(value); return this.setOption('plotArea', value) }
  resetPlotArea(): this { return this.setOption('plotArea', undefined) }
  setMapping(mapping: ChartSemanticOptions['mapping']): this { return this.setOption('mapping', mapping) }
  setUseDateAxis(value: boolean): this { return this.setOption('mapping', { useDateAxis: value }) }
  resetUseDateAxis(): this { return this.setUseDateAxis(false) }
  setAxisPointer(value: ChartNullablePatch<ChartAxisPointerOptions> | undefined): this { return this.setOption('axisPointer', chartAxisPointerValues(value)) }
  clearAxisPointer(target?: ChartAxisPointerTarget): this { return this.setOption('axisPointer', clearChartAxisPointer(this.value.options?.axisPointer, target)) }
  setBubbleMapping(mapping: ChartBubbleMappingOptions): this { assertChartBubbleType(this.value.type); return this.setOption('mapping', { bubble: mapping }) }
  clearBubbleMapping(): this { assertChartBubbleType(this.value.type); return this.setOption('mapping', { bubble: undefined }) }
  setHistogramField(index: number): this { assertChartHistogramType(this.value.type); validateChartSeriesField(index); return this.setValueFields([index]) }
  clearHistogramField(): this { assertChartHistogramType(this.value.type); return this.setValueFields([]) }
  setBinCount(count: number): this { assertChartHistogramType(this.value.type); return isChartHistogramAuthoredNumber(count) ? this.setOption('histogram', { binning: { mode: 'count', count } }) : this }
  setBinWidth(width: number): this { assertChartHistogramType(this.value.type); return isChartHistogramAuthoredNumber(width) ? this.setOption('histogram', { binning: { mode: 'width', width } }) : this }
  resetBinning(): this { assertChartHistogramType(this.value.type); return this.setOption('histogram', { binning: undefined }) }
  setUnderflowThreshold(value: number): this { assertChartHistogramType(this.value.type); return isChartHistogramAuthoredNumber(value) ? this.setOption('histogram', { underflowThreshold: value }) : this }
  clearUnderflowThreshold(): this { assertChartHistogramType(this.value.type); return this.setOption('histogram', { underflowThreshold: undefined }) }
  setOverflowThreshold(value: number): this { assertChartHistogramType(this.value.type); return isChartHistogramAuthoredNumber(value) ? this.setOption('histogram', { overflowThreshold: value }) : this }
  clearOverflowThreshold(): this { assertChartHistogramType(this.value.type); return this.setOption('histogram', { overflowThreshold: undefined }) }
  setBinGap(value: number): this { assertChartHistogramType(this.value.type); return isChartHistogramAuthoredNumber(value) ? this.setOption('histogram', { binGap: value }) : this }
  resetBinGap(): this { assertChartHistogramType(this.value.type); return this.setOption('histogram', { binGap: undefined }) }
  setHierarchyFields(indexes: readonly number[]): this {
    const fields = this.value.type === 'sunburst' ? chartSunburstHierarchyFields(indexes)
      : (assertChartTreemapType(this.value.type), chartTreemapHierarchyFields(indexes))
    return this.setOption('mapping', { hierarchyIndexes: fields })
  }
  setValueField(index: number): this {
    const field = this.value.type === 'sunburst' ? chartSunburstValueField(index)
      : (assertChartTreemapType(this.value.type), chartTreemapValueField(index))
    return this.setValueFields([field])
  }
  setParentLabelLayout(layout: NonNullable<ChartTreemapOptions['parentLabelLayout']>): this { assertChartTreemapType(this.value.type); return this.setOption('treemap', { parentLabelLayout: chartTreemapParentLabelLayout(layout) }) }
  resetParentLabelLayout(): this { assertChartTreemapType(this.value.type); return this.setOption('treemap', { parentLabelLayout: undefined }) }
  setTreemapLabel(label: ChartNullablePatch<ChartTreemapLabelOptions>): this { assertChartTreemapType(this.value.type); return this.setOption('treemap', { label: chartTreemapLabelValues(label) }) }
  resetTreemapLabel(): this { assertChartTreemapType(this.value.type); return this.setOption('treemap', { label: undefined }) }
  setSunburstLabel(label: ChartNullablePatch<ChartSunburstLabelOptions>): this { assertChartSunburstType(this.value.type); return this.setOption('sunburst', { label: chartSunburstLabelValues(label) }) }
  resetSunburstLabel(): this { assertChartSunburstType(this.value.type); return this.setOption('sunburst', { label: undefined }) }
  setCenterLabel(label: ChartNullablePatch<ChartSunburstCenterLabelOptions>): this { assertChartSunburstType(this.value.type); return this.setOption('sunburst', { centerLabel: chartSunburstCenterLabelValues(label) }) }
  resetCenterLabel(): this { assertChartSunburstType(this.value.type); return this.setOption('sunburst', { centerLabel: undefined }) }
  setChordMapping(mapping: ChartChordMapping): this { assertChartChordType(this.value.type); return this.setOption('mapping', { chord: { ...chartChordMappingValues(mapping), valueIndex: mapping.valueIndex }, edge: undefined }) }
  setChordLayout(layout: ChartNullablePatch<ChartChordLayoutOptions>): this {
    assertChartChordType(this.value.type)
    return this.setOption('chord', chartChordLayoutPatch(this.value.options?.chord, layout))
  }
  resetChordLayout(): this {
    assertChartChordType(this.value.type)
    return this.setOption('chord', { layout: undefined, startAngle: undefined, clockwise: undefined,
      padAngle: undefined, minAngle: undefined, innerRadiusRatio: undefined, outerRadiusRatio: undefined })
  }
  setChordNode(node: ChartNullablePatch<ChartChordNodeOptions>): this { assertChartChordType(this.value.type); return this.setOption('chord', { node: chartChordNodeValues(node) }) }
  resetChordNode(): this { assertChartChordType(this.value.type); return this.setOption('chord', { node: undefined }) }
  setChordLabel(label: ChartNullablePatch<ChartChordLabelOptions>): this { assertChartChordType(this.value.type); return this.setOption('chord', { label: chartChordLabelValues(label) }) }
  resetChordLabel(): this { assertChartChordType(this.value.type); return this.setOption('chord', { label: undefined }) }
  setChordRibbon(ribbon: ChartNullablePatch<ChartChordRibbonOptions>): this { assertChartChordType(this.value.type); return this.setOption('chord', chartChordRibbonPatch(this.value.options?.chord, ribbon)) }
  resetChordRibbon(): this { assertChartChordType(this.value.type); return this.setOption('chord', { ribbon: undefined, ribbonOpacity: undefined }) }
  setChordEmphasis(emphasis: ChartNullablePatch<ChartChordEmphasisOptions>): this { assertChartChordType(this.value.type); return this.setOption('chord', { emphasis: chartChordEmphasisValues(emphasis) }) }
  resetChordEmphasis(): this { assertChartChordType(this.value.type); return this.setOption('chord', { emphasis: undefined }) }
  setCandlestickFields(fields: ChartCandlestickMappingOptions): this { assertChartCandlestickType(this.value.type); return this.setOption('mapping', { candlestick: chartCandlestickFields(fields) }) }
  clearCandlestickFields(): this { assertChartCandlestickType(this.value.type); return this.setOption('mapping', { candlestick: undefined }) }
  setRisingStyle(style: ChartNullablePatch<ChartCandlestickStateStyleOptions>): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { rising: chartCandlestickStateStyleValues(style) }) }
  clearRisingStyle(): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { rising: undefined }) }
  setFallingStyle(style: ChartNullablePatch<ChartCandlestickStateStyleOptions>): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { falling: chartCandlestickStateStyleValues(style) }) }
  clearFallingStyle(): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { falling: undefined }) }
  setDojiStyle(style: ChartNullablePatch<ChartCandlestickStateStyleOptions>): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { doji: chartCandlestickStateStyleValues(style) }) }
  clearDojiStyle(): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { doji: undefined }) }
  setCandleWidth(width: number): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { candleWidth: chartCandleWidth(width) }) }
  resetCandleWidth(): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { candleWidth: undefined }) }
  setHighLowLineStyle(style: ChartNullablePatch<ChartCandlestickHighLowLineOptions>): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { highLowLine: chartCandlestickHighLowLineValues(style) }) }
  clearHighLowLineStyle(): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { highLowLine: undefined }) }
  setCloseMarkerStyle(style: ChartNullablePatch<ChartCandlestickCloseMarkerOptions>): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { closeMarker: chartCandlestickCloseMarkerValues(style) }) }
  clearCloseMarkerStyle(): this { assertChartCandlestickType(this.value.type); return this.setOption('candlestick', { closeMarker: undefined }) }
  setAllSeriesStyle(style: ChartNullablePatch<ChartSeriesOptions> | undefined): this {
    const next = chartSeriesStyleValues(style)
    validateChartGradientSeriesPatch(this.value.type, next, '所有系列')
    return this.setOption('allSeriesStyle', next)
  }
  clearAllSeriesStyle(target?: ChartAllSeriesStyleTarget): this { return this.setOption('allSeriesStyle', clearChartAllSeriesStyle(this.value.options?.allSeriesStyle, target)) }
  setSeries(selector: ChartSeriesSelector, style: ChartNullablePatch<ChartSeriesOptions> | undefined): this {
    const next = chartSeriesStyleValues(style)
    validateChartGradientSeriesPatch(this.value.type, next)
    return this.setOptions(patchChartSeriesOverride(this.value.options, selector, next))
  }
  clearSeries(selector: ChartSeriesSelector, target?: ChartSeriesClearTarget): this {
    validateChartSeriesSelector(selector)
    return this.setOptions(patchChartSeriesOverride(this.value.options, selector, clearChartSeriesStyle(chartSeriesOverride(this.value.options, selector), target)))
  }
  clearAllSeriesOverrides(): this { return this.setOptions({ series: {}, namedSeries: [] }) }
  setPositiveStyle(selector: ChartSeriesSelector, value: ChartNullablePatch<ChartWaterfallSeriesStyle>): this {
    assertChartWaterfallType(this.value.type)
    return this.setOptions(patchChartWaterfallStyle(this.value.options, selector, 'positive', value))
  }
  clearPositiveStyle(selector: ChartSeriesSelector): this {
    assertChartWaterfallType(this.value.type)
    return this.setOptions(patchChartWaterfallStyle(this.value.options, selector, 'positive', undefined))
  }
  setNegativeStyle(selector: ChartSeriesSelector, value: ChartNullablePatch<ChartWaterfallSeriesStyle>): this {
    assertChartWaterfallType(this.value.type)
    return this.setOptions(patchChartWaterfallStyle(this.value.options, selector, 'negative', value))
  }
  clearNegativeStyle(selector: ChartSeriesSelector): this {
    assertChartWaterfallType(this.value.type)
    return this.setOptions(patchChartWaterfallStyle(this.value.options, selector, 'negative', undefined))
  }
  setSubtotalStyle(selector: ChartSeriesSelector, value: ChartNullablePatch<ChartWaterfallSeriesStyle>): this {
    assertChartWaterfallType(this.value.type)
    return this.setOptions(patchChartWaterfallStyle(this.value.options, selector, 'subtotal', value))
  }
  clearSubtotalStyle(selector: ChartSeriesSelector): this {
    assertChartWaterfallType(this.value.type)
    return this.setOptions(patchChartWaterfallStyle(this.value.options, selector, 'subtotal', undefined))
  }
  setConnector(value: boolean | ChartNullablePatch<ChartWaterfallConnectorOptions>): this {
    assertChartWaterfallType(this.value.type)
    return this.setOption('waterfall', { connector: chartWaterfallConnectorValues(value) })
  }
  clearConnector(): this { assertChartWaterfallType(this.value.type); return this.setOption('waterfall', { connector: undefined }) }
  setStackType(value: ChartWaterfallStackType): this {
    assertChartWaterfallType(this.value.type); validateChartWaterfallStackType(value)
    return this.setOption('waterfall', { stackType: value, ...(value === 'stacked' ? { pointRoles: undefined } : {}) })
  }
  resetStackType(): this { assertChartWaterfallType(this.value.type); return this.setOption('waterfall', { stackType: undefined }) }
  setUseSubtotal(value: boolean): this {
    assertChartWaterfallType(this.value.type); validateChartWaterfallSubtotalValue(value)
    return this.setOption('waterfall', { useSubtotal: value })
  }
  resetUseSubtotal(): this { assertChartWaterfallType(this.value.type); return this.setOption('waterfall', { useSubtotal: undefined }) }
  setBarStyle(value: ChartNullablePatch<ChartParetoBarStyleOptions>): this {
    assertChartParetoType(this.value.type)
    return this.setOption('pareto', { barStyle: chartParetoBarStyleValues(value) })
  }
  clearBarStyle(): this { assertChartParetoType(this.value.type); return this.setOption('pareto', { barStyle: undefined }) }
  setCumulativeLineStyle(value: ChartNullablePatch<ChartParetoLineStyleOptions>): this {
    assertChartParetoType(this.value.type)
    return this.setOption('pareto', { cumulativeLineStyle: chartParetoLineStyleValues(value) })
  }
  clearCumulativeLineStyle(): this { assertChartParetoType(this.value.type); return this.setOption('pareto', { cumulativeLineStyle: undefined }) }
  setIncludeZeroValues(value: boolean): this {
    assertChartParetoType(this.value.type)
    if (typeof value !== 'boolean') throw new TypeError('是否包含零合计必须是布尔值。')
    return this.setOption('pareto', { includeZeroValues: value })
  }
  resetIncludeZeroValues(): this { assertChartParetoType(this.value.type); return this.setOption('pareto', { includeZeroValues: undefined }) }
  setVisualMapType(value: ChartHeatmapVisualMapType): this {
    assertChartHeatmapType(this.value.type)
    return this.setOption('heatmap', { visualMapType: chartHeatmapVisualMapType(value) })
  }
  resetVisualMapType(): this { assertChartHeatmapType(this.value.type); return this.setOption('heatmap', { visualMapType: undefined }) }
  setValueRange(min: number, max: number): this {
    assertChartHeatmapType(this.value.type)
    return this.setOption('heatmap', chartHeatmapValueRange(min, max))
  }
  clearValueRange(): this { assertChartHeatmapType(this.value.type); return this.setOption('heatmap', { min: undefined, max: undefined }) }
  setCellLabel(value: ChartNullablePatch<ChartHeatmapLabelOptions>): this {
    assertChartHeatmapType(this.value.type)
    return this.setOption('heatmap', { label: chartHeatmapCellLabelValues(value) })
  }
  clearCellLabel(): this { assertChartHeatmapType(this.value.type); return this.setOption('heatmap', { label: undefined }) }
  setValueUnit(value: string): this {
    assertChartHeatmapType(this.value.type)
    return this.setOption('heatmap', { unit: chartHeatmapValueUnit(value) })
  }
  clearValueUnit(): this { assertChartHeatmapType(this.value.type); return this.setOption('heatmap', { unit: undefined }) }
  setTrendlines(trendlines: readonly ChartTrendlineOptions[]): this { return this.setOption('trendlines', [...trendlines]) }
  setErrorBars(errorBars: readonly ChartErrorBarOptions[]): this { return this.setOption('errorBars', [...errorBars]) }
  setThreeD(threeD: ChartSemanticOptions['threeD']): this { return this.setOption('threeD', threeD) }
  clearThreeD(): this { return this.setOption('threeD', undefined) }
  setDepthAxis(axis: ChartSemanticOptions['depthAxis']): this { return this.setOption('depthAxis', axis) }
  clearDepthAxis(): this { return this.setOption('depthAxis', undefined) }
  setRightYAxis(axis: ChartNullablePatch<ChartAxisOptions> | undefined): this { return this.setOption('rightYAxis', axis === undefined ? undefined : chartAxisPatch(this.value.options?.rightYAxis, axis)) }
  clearRightYAxis(target?: ChartAxisTarget): this { return this.setOption('rightYAxis', clearChartAxis(this.value.options?.rightYAxis, target)) }
  setRightXAxis(axis: ChartNullablePatch<ChartAxisOptions> | undefined): this { return this.setOption('rightXAxis', axis === undefined ? undefined : chartAxisPatch(this.value.options?.rightXAxis, axis)) }
  clearRightXAxis(target?: ChartAxisTarget): this { return this.setOption('rightXAxis', clearChartAxis(this.value.options?.rightXAxis, target)) }
  setRadar(value: ChartNullablePatch<ChartRadarOptions> | undefined): this { assertChartRadarType(this.value.type); return this.setOption('radar', patchChartRadarOptions(this.value.options?.radar, value)) }
  setShape(value: ChartRadarShape | ChartWordCloudShape): this {
    if (this.value.type === 'wordCloud') return this.setOption('wordCloud', { shape: chartWordCloudShape(value) })
    if (value !== 'circle' && value !== 'polygon') throw new TypeError('雷达图形状无效。')
    return this.setRadar({ shape: value })
  }
  resetShape(): this { return this.value.type === 'wordCloud' ? this.setOption('wordCloud', { shape: undefined }) : this.setRadar({ shape: undefined }) }
  setMaskImage(resourceId: string): this { assertChartWordCloudType(this.value.type); return this.setOption('wordCloud', { maskImageId: chartWordCloudMaskImageId(resourceId), maskImage: undefined, maskImageResource: undefined }) }
  /** Local host resource adapter; upstream setMaskImage keeps its ID contract. */
  setMaskImageResource(value: ChartImageResource): this { assertChartWordCloudType(this.value.type); const resource = normalizeChartImageResource(value); return this.setOption('wordCloud', { maskImageId: resource.id, maskImage: undefined, maskImageResource: resource }) }
  clearMaskImage(): this { assertChartWordCloudType(this.value.type); return this.setOption('wordCloud', { maskImageId: undefined, maskImage: undefined, maskImageResource: undefined }) }
  setRepeat(value: boolean): this { assertChartWordCloudType(this.value.type); return this.setOption('wordCloud', { repeat: chartWordCloudRepeat(value) }) }
  resetRepeat(): this { assertChartWordCloudType(this.value.type); return this.setOption('wordCloud', { repeat: undefined }) }
  setLayout(value: ChartRelationLayout): this { assertChartRelationType(this.value.type); return this.setOption('relation', { layout: chartRelationLayoutValue(value) }) }
  resetLayout(): this { assertChartRelationType(this.value.type); return this.setOption('relation', { layout: undefined }) }
  setUseValueAsSymbolSize(value: boolean): this { assertChartRelationType(this.value.type); return this.setOption('relation', { useValueAsSymbolSize: chartRelationBoolean(value) }) }
  resetUseValueAsSymbolSize(): this { assertChartRelationType(this.value.type); return this.setOption('relation', { useValueAsSymbolSize: undefined }) }
  setEmphasisEnabled(value: boolean): this { assertChartRelationType(this.value.type); return this.setOption('relation', { emphasisEnabled: chartRelationBoolean(value) }) }
  resetEmphasisEnabled(): this { assertChartRelationType(this.value.type); return this.setOption('relation', { emphasisEnabled: undefined }) }
  setForce(value: ChartRelationForceOptions): this { assertChartRelationType(this.value.type); return this.setOption('relation', { force: chartRelationForce(value) }) }
  clearForce(): this { assertChartRelationType(this.value.type); return this.setOption('relation', { force: undefined }) }
  setCircularLabelRotation(value: boolean): this { assertChartRelationType(this.value.type); return this.setOption('relation', { circularLabelRotation: chartRelationBoolean(value) }) }
  resetCircularLabelRotation(): this { assertChartRelationType(this.value.type); return this.setOption('relation', { circularLabelRotation: undefined }) }
  setNodeShape(value: ChartPointShape): this { assertChartRelationType(this.value.type); return this.setOption('relation', { nodeShape: chartRelationNodeShape(value) }) }
  resetNodeShape(): this { assertChartRelationType(this.value.type); return this.setOption('relation', { nodeShape: undefined }) }
  setFill(value: boolean): this { return this.setRadar({ fill: value }) }
  resetFill(): this { return this.setRadar({ fill: undefined }) }
  setRadarAxisLabel(value: ChartNullablePatch<ChartRadarAxisLabelOptions>): this { return this.setRadar({ axisLabel: value }) }
  resetRadarAxisLabel(): this { return this.setRadar({ axisLabel: undefined }) }
  setGauge(value: ChartGaugeOptions | undefined): this { return this.setOption('gauge', patchChartGaugeOptions(this.value.options?.gauge, value)) }
  setGaugePreset(preset: ChartGaugePreset): this { return this.setGauge(chartGaugePresetOptions(preset)) }
  setGaugeValueField(index: number): this {
    const mapping = chartGaugeValueFieldMapping(this.value.options?.mapping, index, this.value.categoryField ?? 0)
    const options = mergeChartOptions(this.value.options, { mapping })
    this.value = { ...this.value, valueFields: [index], options }; return this
  }
  setGaugeMode(value: ChartGaugeMode): this { return this.setGauge({ mode: value }) }
  resetGaugeMode(): this { return this.setGauge({ mode: undefined }) }
  setGaugeScale(value: ChartGaugeNullablePatch<ChartGaugeScaleOptions>): this { return this.setGauge(chartGaugeNullableValues<ChartGaugeScaleOptions>(value)) }
  resetGaugeScale(): this { return this.setGauge({ min: undefined, max: undefined, splitNumber: undefined }) }
  setGaugeTicks(value: ChartGaugeTicksPatch): this { return this.setGauge(chartGaugeTicksOptions(value)) }
  setGaugeAngles(value: ChartGaugeNullablePatch<ChartGaugeAnglesOptions>): this { return this.setGauge(chartGaugeNullableValues<ChartGaugeAnglesOptions>(value)) }
  resetGaugeAngles(): this { return this.setGauge({ startAngle: undefined, endAngle: undefined }) }
  setGaugeRanges(value: readonly ChartGaugeRangeOptions[]): this { return this.setGauge(chartGaugeRangesOptions(value)) }
  resetGaugeRanges(): this { return this.setGauge({ ranges: undefined }) }
  setGaugeAxisLine(value: ChartGaugeNullablePatch<ChartGaugeAxisLineOptions>): this { return this.setGauge({ axisLine: chartGaugeNullableValues<ChartGaugeAxisLineOptions>(value) }) }
  resetGaugeAxisLine(): this { return this.setGauge({ axisLine: undefined }) }
  setGaugeAxisTick(value: ChartGaugeNullablePatch<ChartGaugeAxisTickOptions>): this { return this.setGauge({ axisTick: chartGaugeNullableValues<ChartGaugeAxisTickOptions>(value) }) }
  resetGaugeAxisTick(): this { return this.setGauge({ axisTick: undefined }) }
  setGaugeSplitLine(value: ChartGaugeNullablePatch<ChartGaugeSplitLineOptions>): this { return this.setGauge({ splitLine: chartGaugeNullableValues<ChartGaugeSplitLineOptions>(value) }) }
  resetGaugeSplitLine(): this { return this.setGauge({ splitLine: undefined }) }
  setGaugeAxisLabel(value: ChartGaugeNullablePatch<ChartGaugeAxisLabelOptions>): this { return this.setGauge({ axisLabel: chartGaugeNullableValues<ChartGaugeAxisLabelOptions>(value) }) }
  resetGaugeAxisLabel(): this { return this.setGauge({ axisLabel: undefined }) }
  setGaugePointer(value: ChartGaugeNullablePatch<ChartGaugePointerOptions>): this { return this.setGauge({ pointer: chartGaugeNullableValues<ChartGaugePointerOptions>(value) }) }
  resetGaugePointer(): this { return this.setGauge({ pointer: undefined }) }
  setGaugeAnchor(value: ChartGaugeNullablePatch<ChartGaugeAnchorOptions>): this { return this.setGauge({ anchor: chartGaugeNullableValues<ChartGaugeAnchorOptions>(value) }) }
  resetGaugeAnchor(): this { return this.setGauge({ anchor: undefined }) }
  setGaugeProgress(value: ChartGaugeNullablePatch<ChartGaugeProgressOptions>): this { return this.setGauge({ progress: chartGaugeNullableValues<ChartGaugeProgressOptions>(value) }) }
  resetGaugeProgress(): this { return this.setGauge({ progress: undefined }) }
  setGaugeTitle(value: ChartGaugeNullablePatch<ChartGaugeTitleOptions>): this { return this.setGauge({ title: chartGaugeNullableValues<ChartGaugeTitleOptions>(value) }) }
  resetGaugeTitle(): this { return this.setGauge({ title: undefined }) }
  setGaugeDetail(value: ChartGaugeNullablePatch<ChartGaugeDetailOptions>): this { return this.setGauge({ detail: chartGaugeNullableValues<ChartGaugeDetailOptions>(value) }) }
  resetGaugeDetail(): this { return this.setGauge({ detail: undefined }) }
  setLegend(legend: ChartLegendSpec): this { this.value = { ...this.value, legend: chartLegendPatch(this.value.legend, legend) }; return this }
  clearLegend(): this { this.value = { ...this.value, legend: undefined }; return this }
  setXAxis(axis: ChartNullablePatch<ChartAxisOptions>): this { this.value = { ...this.value, xAxis: chartAxisPatch(this.value.xAxis, axis) }; return this }
  setYAxis(axis: ChartNullablePatch<ChartAxisOptions>): this { this.value = { ...this.value, yAxis: chartAxisPatch(this.value.yAxis, axis) }; return this }
  clearXAxis(target?: ChartAxisTarget): this { this.value = { ...this.value, xAxis: clearChartAxis(this.value.xAxis, target) }; return this }
  clearYAxis(target?: ChartAxisTarget): this { this.value = { ...this.value, yAxis: clearChartAxis(this.value.yAxis, target) }; return this }
  setXAxisTitle(title: string): this { return this.setXAxis({ title }) }
  clearXAxisTitle(): this { return this.setXAxis({ title: undefined }) }
  setYAxisTitle(title: string): this { return this.setYAxis({ title }) }
  clearYAxisTitle(): this { return this.setYAxis({ title: undefined }) }
  setRightYAxisTitle(title: string): this { return this.setOption('rightYAxis', chartAxisPatch(this.value.options?.rightYAxis, { title })) }
  clearRightYAxisTitle(): this { return this.setOption('rightYAxis', chartAxisPatch(this.value.options?.rightYAxis, { title: undefined })) }
  setRightXAxisTitle(title: string): this { return this.setOption('rightXAxis', chartAxisPatch(this.value.options?.rightXAxis, { title })) }
  clearRightXAxisTitle(): this { return this.setOption('rightXAxis', chartAxisPatch(this.value.options?.rightXAxis, { title: undefined })) }
  describe(context: Omit<ChartDescriptionContext, 'id'> = {}): ChartDescription {
    return describeChartConfiguration(this.value, { ...context, id: this.descriptionId })
  }
}


export type ChartStyleModel = Pick<ChartModel, 'type' | 'title' | 'subtitle' | 'theme' | 'palette' | 'options' | 'legend' | 'categoryField' | 'valueFields' | 'seriesToCategory' | 'xAxis' | 'yAxis'>
export type ChartStylePatch = Partial<ChartStyleModel>
/** All hosts share the same chart option semantics and fluent editing API. */
export abstract class ChartStyleFacade<T extends ChartStyleModel = ChartStyleModel> {
  protected abstract model(): T
  abstract update(info: ChartStylePatch): Promise<this>
  async setValueFields(fields: readonly number[]): Promise<this> {
    const values = [...fields]
    for (const field of values) validateChartSeriesField(field)
    return this.update({ valueFields: values })
  }
  getType(): ChartType { return this.model().type }
  getTheme(): string | undefined { return this.model().theme }
  protected chartOptions(): ChartSemanticOptions { return cloneChartOptions(this.model().options) ?? {} }
  getAreaLineStyle(): ChartAreaLineStyle { return resolveChartAreaLineStyle(this.model()) }
  getInvalidValueStrategy(): ChartInvalidValueStrategy { return this.model().options?.invalidValueStrategy ?? CHART_INVALID_VALUE_STRATEGY_DEFAULT }
  async setType(type: ChartType): Promise<this> { resolveChartType(type); return this.update({ type }) }
  async setTitle(title: ChartTitleSpec | undefined): Promise<this> { const patch = chartTitlePatch(title); return Object.keys(patch).length ? this.update(patch) : this }
  async clearTitle(): Promise<this> { return this.setTitle(undefined) }
  async setSubtitle(subtitle: ChartSubtitleSpec | undefined): Promise<this> { const patch = chartTitlePatch(subtitle, 'subtitle'); return Object.keys(patch).length ? this.update(patch) : this }
  async clearSubtitle(): Promise<this> { return this.setSubtitle(undefined) }
  async setPalette(palette: readonly string[]): Promise<this> { return this.update({ palette: [...palette] }) }
  async setTheme(theme: string): Promise<this> {
    if (typeof theme !== 'string' || !theme.trim() || theme.length > 4096) throw new TypeError('图表主题名称无效。')
    return this.update({ theme })
  }
  protected async updateChartOptions(options: ChartSemanticOptions): Promise<this> {
    validateChartOptions(options, { partial: true })
    return this.update({ options: cloneOptionValue(options) as ChartSemanticOptions })
  }
  async setOption<K extends keyof ChartSemanticOptions>(key: K, value: ChartSemanticOptions[K]): Promise<this> { return this.updateChartOptions(chartOptionPatch(key, value)) }
  async setAreaLineStyle(value: ChartAreaLineStyle): Promise<this> { return this.updateChartOptions(chartAreaLineStylePatch(this.model().type, chartAreaLineStyleValue(value))) }
  async clearAreaLineStyle(): Promise<this> { return this.updateChartOptions(chartAreaLineStylePatch(this.model().type, undefined)) }
  async setInvalidValueStrategy(value: ChartInvalidValueStrategy): Promise<this> { return this.setOption('invalidValueStrategy', chartInvalidValueStrategyValue(value)) }
  async resetInvalidValueStrategy(): Promise<this> { return this.setOption('invalidValueStrategy', undefined) }
  async setAutoGradientFill(value: boolean): Promise<this> { validateChartAutomaticGradientValue(value); return this.setOption('autoGradientFill', value) }
  async resetAutoGradientFill(): Promise<this> { return this.setOption('autoGradientFill', undefined) }
  async setPlotArea(value: ChartPlotAreaOptions): Promise<this> { validateChartPlotArea(value); return this.setOption('plotArea', value) }
  async resetPlotArea(): Promise<this> { return this.setOption('plotArea', undefined) }
  async setMapping(mapping: ChartSemanticOptions['mapping']): Promise<this> { return this.setOption('mapping', mapping) }
  async setUseDateAxis(value: boolean): Promise<this> { return this.setOption('mapping', { useDateAxis: value }) }
  async resetUseDateAxis(): Promise<this> { return this.setUseDateAxis(false) }
  async setAxisPointer(value: ChartNullablePatch<ChartAxisPointerOptions> | undefined): Promise<this> { return this.setOption('axisPointer', chartAxisPointerValues(value)) }
  async clearAxisPointer(target?: ChartAxisPointerTarget): Promise<this> { return this.setOption('axisPointer', clearChartAxisPointer(this.model().options?.axisPointer, target)) }
  async setBubbleMapping(mapping: ChartBubbleMappingOptions): Promise<this> { assertChartBubbleType(this.model().type); return this.setOption('mapping', { bubble: mapping }) }
  async clearBubbleMapping(): Promise<this> { assertChartBubbleType(this.model().type); return this.setOption('mapping', { bubble: undefined }) }
  async setHistogramField(index: number): Promise<this> { assertChartHistogramType(this.model().type); validateChartSeriesField(index); return this.setValueFields([index]) }
  async clearHistogramField(): Promise<this> { assertChartHistogramType(this.model().type); return this.setValueFields([]) }
  async setBinCount(count: number): Promise<this> { assertChartHistogramType(this.model().type); return isChartHistogramAuthoredNumber(count) ? this.setOption('histogram', { binning: { mode: 'count', count } }) : this }
  async setBinWidth(width: number): Promise<this> { assertChartHistogramType(this.model().type); return isChartHistogramAuthoredNumber(width) ? this.setOption('histogram', { binning: { mode: 'width', width } }) : this }
  async resetBinning(): Promise<this> { assertChartHistogramType(this.model().type); return this.setOption('histogram', { binning: undefined }) }
  async setUnderflowThreshold(value: number): Promise<this> { assertChartHistogramType(this.model().type); return isChartHistogramAuthoredNumber(value) ? this.setOption('histogram', { underflowThreshold: value }) : this }
  async clearUnderflowThreshold(): Promise<this> { assertChartHistogramType(this.model().type); return this.setOption('histogram', { underflowThreshold: undefined }) }
  async setOverflowThreshold(value: number): Promise<this> { assertChartHistogramType(this.model().type); return isChartHistogramAuthoredNumber(value) ? this.setOption('histogram', { overflowThreshold: value }) : this }
  async clearOverflowThreshold(): Promise<this> { assertChartHistogramType(this.model().type); return this.setOption('histogram', { overflowThreshold: undefined }) }
  async setBinGap(value: number): Promise<this> { assertChartHistogramType(this.model().type); return isChartHistogramAuthoredNumber(value) ? this.setOption('histogram', { binGap: value }) : this }
  async resetBinGap(): Promise<this> { assertChartHistogramType(this.model().type); return this.setOption('histogram', { binGap: undefined }) }
  async setHierarchyFields(indexes: readonly number[]): Promise<this> {
    const type = this.model().type, fields = type === 'sunburst' ? chartSunburstHierarchyFields(indexes)
      : (assertChartTreemapType(type), chartTreemapHierarchyFields(indexes))
    return this.setOption('mapping', { hierarchyIndexes: fields })
  }
  async setValueField(index: number): Promise<this> {
    const type = this.model().type, field = type === 'sunburst' ? chartSunburstValueField(index)
      : (assertChartTreemapType(type), chartTreemapValueField(index))
    return this.setValueFields([field])
  }
  async setParentLabelLayout(layout: NonNullable<ChartTreemapOptions['parentLabelLayout']>): Promise<this> { assertChartTreemapType(this.model().type); return this.setOption('treemap', { parentLabelLayout: chartTreemapParentLabelLayout(layout) }) }
  async resetParentLabelLayout(): Promise<this> { assertChartTreemapType(this.model().type); return this.setOption('treemap', { parentLabelLayout: undefined }) }
  async setTreemapLabel(label: ChartNullablePatch<ChartTreemapLabelOptions>): Promise<this> { assertChartTreemapType(this.model().type); return this.setOption('treemap', { label: chartTreemapLabelValues(label) }) }
  async resetTreemapLabel(): Promise<this> { assertChartTreemapType(this.model().type); return this.setOption('treemap', { label: undefined }) }
  async setSunburstLabel(label: ChartNullablePatch<ChartSunburstLabelOptions>): Promise<this> { assertChartSunburstType(this.model().type); return this.setOption('sunburst', { label: chartSunburstLabelValues(label) }) }
  async resetSunburstLabel(): Promise<this> { assertChartSunburstType(this.model().type); return this.setOption('sunburst', { label: undefined }) }
  async setCenterLabel(label: ChartNullablePatch<ChartSunburstCenterLabelOptions>): Promise<this> { assertChartSunburstType(this.model().type); return this.setOption('sunburst', { centerLabel: chartSunburstCenterLabelValues(label) }) }
  async resetCenterLabel(): Promise<this> { assertChartSunburstType(this.model().type); return this.setOption('sunburst', { centerLabel: undefined }) }
  async setChordMapping(mapping: ChartChordMapping): Promise<this> { assertChartChordType(this.model().type); return this.setOption('mapping', { chord: { ...chartChordMappingValues(mapping), valueIndex: mapping.valueIndex }, edge: undefined }) }
  async setChordLayout(layout: ChartNullablePatch<ChartChordLayoutOptions>): Promise<this> {
    const model = this.model(); assertChartChordType(model.type)
    return this.setOption('chord', chartChordLayoutPatch(model.options?.chord, layout))
  }
  async resetChordLayout(): Promise<this> {
    assertChartChordType(this.model().type)
    return this.setOption('chord', { layout: undefined, startAngle: undefined, clockwise: undefined,
      padAngle: undefined, minAngle: undefined, innerRadiusRatio: undefined, outerRadiusRatio: undefined })
  }
  async setChordNode(node: ChartNullablePatch<ChartChordNodeOptions>): Promise<this> { assertChartChordType(this.model().type); return this.setOption('chord', { node: chartChordNodeValues(node) }) }
  async resetChordNode(): Promise<this> { assertChartChordType(this.model().type); return this.setOption('chord', { node: undefined }) }
  async setChordLabel(label: ChartNullablePatch<ChartChordLabelOptions>): Promise<this> { assertChartChordType(this.model().type); return this.setOption('chord', { label: chartChordLabelValues(label) }) }
  async resetChordLabel(): Promise<this> { assertChartChordType(this.model().type); return this.setOption('chord', { label: undefined }) }
  async setChordRibbon(ribbon: ChartNullablePatch<ChartChordRibbonOptions>): Promise<this> { const model = this.model(); assertChartChordType(model.type); return this.setOption('chord', chartChordRibbonPatch(model.options?.chord, ribbon)) }
  async resetChordRibbon(): Promise<this> { assertChartChordType(this.model().type); return this.setOption('chord', { ribbon: undefined, ribbonOpacity: undefined }) }
  async setChordEmphasis(emphasis: ChartNullablePatch<ChartChordEmphasisOptions>): Promise<this> { assertChartChordType(this.model().type); return this.setOption('chord', { emphasis: chartChordEmphasisValues(emphasis) }) }
  async resetChordEmphasis(): Promise<this> { assertChartChordType(this.model().type); return this.setOption('chord', { emphasis: undefined }) }
  async setCandlestickFields(fields: ChartCandlestickMappingOptions): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('mapping', { candlestick: chartCandlestickFields(fields) }) }
  async clearCandlestickFields(): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('mapping', { candlestick: undefined }) }
  async setRisingStyle(style: ChartNullablePatch<ChartCandlestickStateStyleOptions>): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { rising: chartCandlestickStateStyleValues(style) }) }
  async clearRisingStyle(): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { rising: undefined }) }
  async setFallingStyle(style: ChartNullablePatch<ChartCandlestickStateStyleOptions>): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { falling: chartCandlestickStateStyleValues(style) }) }
  async clearFallingStyle(): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { falling: undefined }) }
  async setDojiStyle(style: ChartNullablePatch<ChartCandlestickStateStyleOptions>): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { doji: chartCandlestickStateStyleValues(style) }) }
  async clearDojiStyle(): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { doji: undefined }) }
  async setCandleWidth(width: number): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { candleWidth: chartCandleWidth(width) }) }
  async resetCandleWidth(): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { candleWidth: undefined }) }
  async setHighLowLineStyle(style: ChartNullablePatch<ChartCandlestickHighLowLineOptions>): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { highLowLine: chartCandlestickHighLowLineValues(style) }) }
  async clearHighLowLineStyle(): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { highLowLine: undefined }) }
  async setCloseMarkerStyle(style: ChartNullablePatch<ChartCandlestickCloseMarkerOptions>): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { closeMarker: chartCandlestickCloseMarkerValues(style) }) }
  async clearCloseMarkerStyle(): Promise<this> { assertChartCandlestickType(this.model().type); return this.setOption('candlestick', { closeMarker: undefined }) }
  async setAllSeriesStyle(style: ChartNullablePatch<ChartSeriesOptions> | undefined): Promise<this> {
    const next = chartSeriesStyleValues(style)
    validateChartGradientSeriesPatch(this.model().type, next, '所有系列')
    return this.setOption('allSeriesStyle', next)
  }
  async clearAllSeriesStyle(target?: ChartAllSeriesStyleTarget): Promise<this> { return this.setOption('allSeriesStyle', clearChartAllSeriesStyle(this.model().options?.allSeriesStyle, target)) }
  async setSeries(selector: ChartSeriesSelector, style: ChartNullablePatch<ChartSeriesOptions> | undefined): Promise<this> {
    const model = this.model(), next = chartSeriesStyleValues(style)
    validateChartGradientSeriesPatch(model.type, next)
    return this.updateChartOptions(patchChartSeriesOverride(model.options, selector, next))
  }
  async clearSeries(selector: ChartSeriesSelector, target?: ChartSeriesClearTarget): Promise<this> {
    validateChartSeriesSelector(selector)
    return this.updateChartOptions(patchChartSeriesOverride(this.model().options, selector, clearChartSeriesStyle(chartSeriesOverride(this.model().options, selector), target)))
  }
  async clearAllSeriesOverrides(): Promise<this> { return this.updateChartOptions({ series: {}, namedSeries: [] }) }
  async setPositiveStyle(selector: ChartSeriesSelector, value: ChartNullablePatch<ChartWaterfallSeriesStyle>): Promise<this> {
    const model = this.model(); assertChartWaterfallType(model.type)
    return this.updateChartOptions(patchChartWaterfallStyle(model.options, selector, 'positive', value))
  }
  async clearPositiveStyle(selector: ChartSeriesSelector): Promise<this> {
    const model = this.model(); assertChartWaterfallType(model.type)
    return this.updateChartOptions(patchChartWaterfallStyle(model.options, selector, 'positive', undefined))
  }
  async setNegativeStyle(selector: ChartSeriesSelector, value: ChartNullablePatch<ChartWaterfallSeriesStyle>): Promise<this> {
    const model = this.model(); assertChartWaterfallType(model.type)
    return this.updateChartOptions(patchChartWaterfallStyle(model.options, selector, 'negative', value))
  }
  async clearNegativeStyle(selector: ChartSeriesSelector): Promise<this> {
    const model = this.model(); assertChartWaterfallType(model.type)
    return this.updateChartOptions(patchChartWaterfallStyle(model.options, selector, 'negative', undefined))
  }
  async setSubtotalStyle(selector: ChartSeriesSelector, value: ChartNullablePatch<ChartWaterfallSeriesStyle>): Promise<this> {
    const model = this.model(); assertChartWaterfallType(model.type)
    return this.updateChartOptions(patchChartWaterfallStyle(model.options, selector, 'subtotal', value))
  }
  async clearSubtotalStyle(selector: ChartSeriesSelector): Promise<this> {
    const model = this.model(); assertChartWaterfallType(model.type)
    return this.updateChartOptions(patchChartWaterfallStyle(model.options, selector, 'subtotal', undefined))
  }
  async setConnector(value: boolean | ChartNullablePatch<ChartWaterfallConnectorOptions>): Promise<this> {
    assertChartWaterfallType(this.model().type)
    return this.setOption('waterfall', { connector: chartWaterfallConnectorValues(value) })
  }
  async clearConnector(): Promise<this> { assertChartWaterfallType(this.model().type); return this.setOption('waterfall', { connector: undefined }) }
  async setStackType(value: ChartWaterfallStackType): Promise<this> {
    assertChartWaterfallType(this.model().type); validateChartWaterfallStackType(value)
    return this.setOption('waterfall', { stackType: value, ...(value === 'stacked' ? { pointRoles: undefined } : {}) })
  }
  async resetStackType(): Promise<this> { assertChartWaterfallType(this.model().type); return this.setOption('waterfall', { stackType: undefined }) }
  async setUseSubtotal(value: boolean): Promise<this> {
    assertChartWaterfallType(this.model().type); validateChartWaterfallSubtotalValue(value)
    return this.setOption('waterfall', { useSubtotal: value })
  }
  async resetUseSubtotal(): Promise<this> { assertChartWaterfallType(this.model().type); return this.setOption('waterfall', { useSubtotal: undefined }) }
  async setBarStyle(value: ChartNullablePatch<ChartParetoBarStyleOptions>): Promise<this> {
    assertChartParetoType(this.model().type)
    return this.setOption('pareto', { barStyle: chartParetoBarStyleValues(value) })
  }
  async clearBarStyle(): Promise<this> { assertChartParetoType(this.model().type); return this.setOption('pareto', { barStyle: undefined }) }
  async setCumulativeLineStyle(value: ChartNullablePatch<ChartParetoLineStyleOptions>): Promise<this> {
    assertChartParetoType(this.model().type)
    return this.setOption('pareto', { cumulativeLineStyle: chartParetoLineStyleValues(value) })
  }
  async clearCumulativeLineStyle(): Promise<this> { assertChartParetoType(this.model().type); return this.setOption('pareto', { cumulativeLineStyle: undefined }) }
  async setIncludeZeroValues(value: boolean): Promise<this> {
    assertChartParetoType(this.model().type)
    if (typeof value !== 'boolean') throw new TypeError('是否包含零合计必须是布尔值。')
    return this.setOption('pareto', { includeZeroValues: value })
  }
  async resetIncludeZeroValues(): Promise<this> { assertChartParetoType(this.model().type); return this.setOption('pareto', { includeZeroValues: undefined }) }
  async setVisualMapType(value: ChartHeatmapVisualMapType): Promise<this> {
    assertChartHeatmapType(this.model().type)
    return this.setOption('heatmap', { visualMapType: chartHeatmapVisualMapType(value) })
  }
  async resetVisualMapType(): Promise<this> { assertChartHeatmapType(this.model().type); return this.setOption('heatmap', { visualMapType: undefined }) }
  async setValueRange(min: number, max: number): Promise<this> {
    assertChartHeatmapType(this.model().type)
    return this.setOption('heatmap', chartHeatmapValueRange(min, max))
  }
  async clearValueRange(): Promise<this> { assertChartHeatmapType(this.model().type); return this.setOption('heatmap', { min: undefined, max: undefined }) }
  async setCellLabel(value: ChartNullablePatch<ChartHeatmapLabelOptions>): Promise<this> {
    assertChartHeatmapType(this.model().type)
    return this.setOption('heatmap', { label: chartHeatmapCellLabelValues(value) })
  }
  async clearCellLabel(): Promise<this> { assertChartHeatmapType(this.model().type); return this.setOption('heatmap', { label: undefined }) }
  async setValueUnit(value: string): Promise<this> {
    assertChartHeatmapType(this.model().type)
    return this.setOption('heatmap', { unit: chartHeatmapValueUnit(value) })
  }
  async clearValueUnit(): Promise<this> { assertChartHeatmapType(this.model().type); return this.setOption('heatmap', { unit: undefined }) }
  async setTrendlines(trendlines: readonly ChartTrendlineOptions[]): Promise<this> { return this.setOption('trendlines', [...trendlines]) }
  async setErrorBars(errorBars: readonly ChartErrorBarOptions[]): Promise<this> { return this.setOption('errorBars', [...errorBars]) }
  async setRightYAxis(axis: ChartNullablePatch<ChartAxisOptions> | undefined): Promise<this> { return this.setOption('rightYAxis', axis === undefined ? undefined : chartAxisPatch(this.model().options?.rightYAxis, axis)) }
  async clearRightYAxis(target?: ChartAxisTarget): Promise<this> { return this.setOption('rightYAxis', clearChartAxis(this.model().options?.rightYAxis, target)) }
  async setRightXAxis(axis: ChartNullablePatch<ChartAxisOptions> | undefined): Promise<this> { return this.setOption('rightXAxis', axis === undefined ? undefined : chartAxisPatch(this.model().options?.rightXAxis, axis)) }
  async clearRightXAxis(target?: ChartAxisTarget): Promise<this> { return this.setOption('rightXAxis', clearChartAxis(this.model().options?.rightXAxis, target)) }
  async setRadar(value: ChartNullablePatch<ChartRadarOptions> | undefined): Promise<this> { const model = this.model(); assertChartRadarType(model.type); return this.setOption('radar', patchChartRadarOptions(model.options?.radar, value)) }
  async setShape(value: ChartRadarShape | ChartWordCloudShape): Promise<this> {
    if (this.model().type === 'wordCloud') return this.setOption('wordCloud', { shape: chartWordCloudShape(value) })
    if (value !== 'circle' && value !== 'polygon') throw new TypeError('雷达图形状无效。')
    return this.setRadar({ shape: value })
  }
  async resetShape(): Promise<this> { return this.model().type === 'wordCloud' ? this.setOption('wordCloud', { shape: undefined }) : this.setRadar({ shape: undefined }) }
  async setMaskImage(resourceId: string): Promise<this> { assertChartWordCloudType(this.model().type); return this.setOption('wordCloud', { maskImageId: chartWordCloudMaskImageId(resourceId), maskImage: undefined, maskImageResource: undefined }) }
  async setMaskImageResource(value: ChartImageResource): Promise<this> { assertChartWordCloudType(this.model().type); const resource = normalizeChartImageResource(value); return this.setOption('wordCloud', { maskImageId: resource.id, maskImage: undefined, maskImageResource: resource }) }
  async clearMaskImage(): Promise<this> { assertChartWordCloudType(this.model().type); return this.setOption('wordCloud', { maskImageId: undefined, maskImage: undefined, maskImageResource: undefined }) }
  async setRepeat(value: boolean): Promise<this> { assertChartWordCloudType(this.model().type); return this.setOption('wordCloud', { repeat: chartWordCloudRepeat(value) }) }
  async resetRepeat(): Promise<this> { assertChartWordCloudType(this.model().type); return this.setOption('wordCloud', { repeat: undefined }) }
  async setLayout(value: ChartRelationLayout): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { layout: chartRelationLayoutValue(value) }) }
  async resetLayout(): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { layout: undefined }) }
  async setUseValueAsSymbolSize(value: boolean): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { useValueAsSymbolSize: chartRelationBoolean(value) }) }
  async resetUseValueAsSymbolSize(): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { useValueAsSymbolSize: undefined }) }
  async setEmphasisEnabled(value: boolean): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { emphasisEnabled: chartRelationBoolean(value) }) }
  async resetEmphasisEnabled(): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { emphasisEnabled: undefined }) }
  async setForce(value: ChartRelationForceOptions): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { force: chartRelationForce(value) }) }
  async clearForce(): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { force: undefined }) }
  async setCircularLabelRotation(value: boolean): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { circularLabelRotation: chartRelationBoolean(value) }) }
  async resetCircularLabelRotation(): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { circularLabelRotation: undefined }) }
  async setNodeShape(value: ChartPointShape): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { nodeShape: chartRelationNodeShape(value) }) }
  async resetNodeShape(): Promise<this> { assertChartRelationType(this.model().type); return this.setOption('relation', { nodeShape: undefined }) }
  async setFill(value: boolean): Promise<this> { return this.setRadar({ fill: value }) }
  async resetFill(): Promise<this> { return this.setRadar({ fill: undefined }) }
  async setRadarAxisLabel(value: ChartNullablePatch<ChartRadarAxisLabelOptions>): Promise<this> { return this.setRadar({ axisLabel: value }) }
  async resetRadarAxisLabel(): Promise<this> { return this.setRadar({ axisLabel: undefined }) }
  async setGauge(value: ChartGaugeOptions | undefined): Promise<this> { return this.setOption('gauge', patchChartGaugeOptions(this.model().options?.gauge, value)) }
  async setGaugePreset(preset: ChartGaugePreset): Promise<this> { return this.setGauge(chartGaugePresetOptions(preset)) }
  async setGaugeValueField(index: number): Promise<this> {
    const model = this.model(), mapping = chartGaugeValueFieldMapping(model.options?.mapping, index, model.categoryField)
    return this.update({ valueFields: [index], options: { mapping } })
  }
  async setGaugeMode(value: ChartGaugeMode): Promise<this> { return this.setGauge({ mode: value }) }
  async resetGaugeMode(): Promise<this> { return this.setGauge({ mode: undefined }) }
  async setGaugeScale(value: ChartGaugeNullablePatch<ChartGaugeScaleOptions>): Promise<this> { return this.setGauge(chartGaugeNullableValues<ChartGaugeScaleOptions>(value)) }
  async resetGaugeScale(): Promise<this> { return this.setGauge({ min: undefined, max: undefined, splitNumber: undefined }) }
  async setGaugeTicks(value: ChartGaugeTicksPatch): Promise<this> { return this.setGauge(chartGaugeTicksOptions(value)) }
  async setGaugeAngles(value: ChartGaugeNullablePatch<ChartGaugeAnglesOptions>): Promise<this> { return this.setGauge(chartGaugeNullableValues<ChartGaugeAnglesOptions>(value)) }
  async resetGaugeAngles(): Promise<this> { return this.setGauge({ startAngle: undefined, endAngle: undefined }) }
  async setGaugeRanges(value: readonly ChartGaugeRangeOptions[]): Promise<this> { return this.setGauge(chartGaugeRangesOptions(value)) }
  async resetGaugeRanges(): Promise<this> { return this.setGauge({ ranges: undefined }) }
  async setGaugeAxisLine(value: ChartGaugeNullablePatch<ChartGaugeAxisLineOptions>): Promise<this> { return this.setGauge({ axisLine: chartGaugeNullableValues<ChartGaugeAxisLineOptions>(value) }) }
  async resetGaugeAxisLine(): Promise<this> { return this.setGauge({ axisLine: undefined }) }
  async setGaugeAxisTick(value: ChartGaugeNullablePatch<ChartGaugeAxisTickOptions>): Promise<this> { return this.setGauge({ axisTick: chartGaugeNullableValues<ChartGaugeAxisTickOptions>(value) }) }
  async resetGaugeAxisTick(): Promise<this> { return this.setGauge({ axisTick: undefined }) }
  async setGaugeSplitLine(value: ChartGaugeNullablePatch<ChartGaugeSplitLineOptions>): Promise<this> { return this.setGauge({ splitLine: chartGaugeNullableValues<ChartGaugeSplitLineOptions>(value) }) }
  async resetGaugeSplitLine(): Promise<this> { return this.setGauge({ splitLine: undefined }) }
  async setGaugeAxisLabel(value: ChartGaugeNullablePatch<ChartGaugeAxisLabelOptions>): Promise<this> { return this.setGauge({ axisLabel: chartGaugeNullableValues<ChartGaugeAxisLabelOptions>(value) }) }
  async resetGaugeAxisLabel(): Promise<this> { return this.setGauge({ axisLabel: undefined }) }
  async setGaugePointer(value: ChartGaugeNullablePatch<ChartGaugePointerOptions>): Promise<this> { return this.setGauge({ pointer: chartGaugeNullableValues<ChartGaugePointerOptions>(value) }) }
  async resetGaugePointer(): Promise<this> { return this.setGauge({ pointer: undefined }) }
  async setGaugeAnchor(value: ChartGaugeNullablePatch<ChartGaugeAnchorOptions>): Promise<this> { return this.setGauge({ anchor: chartGaugeNullableValues<ChartGaugeAnchorOptions>(value) }) }
  async resetGaugeAnchor(): Promise<this> { return this.setGauge({ anchor: undefined }) }
  async setGaugeProgress(value: ChartGaugeNullablePatch<ChartGaugeProgressOptions>): Promise<this> { return this.setGauge({ progress: chartGaugeNullableValues<ChartGaugeProgressOptions>(value) }) }
  async resetGaugeProgress(): Promise<this> { return this.setGauge({ progress: undefined }) }
  async setGaugeTitle(value: ChartGaugeNullablePatch<ChartGaugeTitleOptions>): Promise<this> { return this.setGauge({ title: chartGaugeNullableValues<ChartGaugeTitleOptions>(value) }) }
  async resetGaugeTitle(): Promise<this> { return this.setGauge({ title: undefined }) }
  async setGaugeDetail(value: ChartGaugeNullablePatch<ChartGaugeDetailOptions>): Promise<this> { return this.setGauge({ detail: chartGaugeNullableValues<ChartGaugeDetailOptions>(value) }) }
  async resetGaugeDetail(): Promise<this> { return this.setGauge({ detail: undefined }) }
  async setLegend(legend: ChartLegendSpec): Promise<this> { return this.update({ legend: { ...this.model().legend, ...chartLegendPatch(this.model().legend, legend) } }) }
  async clearLegend(): Promise<this> { return this.update({ legend: { ...defaultChartLegend(this.model().type), font: undefined, selectMode: undefined, wrap: undefined } }) }
  async setXAxis(axis: ChartNullablePatch<ChartAxisOptions>): Promise<this> { return this.update({ xAxis: chartAxisPatch(this.model().xAxis, axis) }) }
  async setYAxis(axis: ChartNullablePatch<ChartAxisOptions>): Promise<this> { return this.update({ yAxis: chartAxisPatch(this.model().yAxis, axis) }) }
  async clearXAxis(target?: ChartAxisTarget): Promise<this> { return this.update({ xAxis: clearChartAxis(this.model().xAxis, target) }) }
  async clearYAxis(target?: ChartAxisTarget): Promise<this> { return this.update({ yAxis: clearChartAxis(this.model().yAxis, target) }) }
  async setXAxisTitle(title: string): Promise<this> { return this.setXAxis({ title }) }
  async clearXAxisTitle(): Promise<this> { return this.setXAxis({ title: undefined }) }
  async setYAxisTitle(title: string): Promise<this> { return this.setYAxis({ title }) }
  async clearYAxisTitle(): Promise<this> { return this.setYAxis({ title: undefined }) }
  async setRightYAxisTitle(title: string): Promise<this> { return this.setOption('rightYAxis', chartAxisPatch(this.model().options?.rightYAxis, { title })) }
  async clearRightYAxisTitle(): Promise<this> { return this.setOption('rightYAxis', chartAxisPatch(this.model().options?.rightYAxis, { title: undefined })) }
  async setRightXAxisTitle(title: string): Promise<this> { return this.setOption('rightXAxis', chartAxisPatch(this.model().options?.rightXAxis, { title })) }
  async clearRightXAxisTitle(): Promise<this> { return this.setOption('rightXAxis', chartAxisPatch(this.model().options?.rightXAxis, { title: undefined })) }
}

function chartOptionPatch<K extends keyof ChartSemanticOptions>(key: K, value: ChartSemanticOptions[K]): ChartSemanticOptions {
  const patch: ChartSemanticOptions = {}
  Object.assign(patch, { [key]: value })
  validateChartOptions(patch, { partial: true })
  return cloneOptionValue(patch) as ChartSemanticOptions
}
function validateChartSeriesField(field: number): void { if (!Number.isSafeInteger(field) || field < 0) throw new RangeError('图表系列字段须为非负安全整数。') }
function validateChartAutomaticGradientValue(value: boolean): void { if (typeof value !== 'boolean') throw new TypeError('自动渐变设置须为布尔值。') }
function validateChartWaterfallStackType(value: ChartWaterfallStackType): void {
  if (value !== 'arrangement' && value !== 'stacked') throw new TypeError('瀑布图排列方式无效。')
}
function validateChartWaterfallSubtotalValue(value: boolean): void { if (typeof value !== 'boolean') throw new TypeError('瀑布图自动小计设置须为布尔值。') }
function assertChartRadarType(type: ChartType): void { if (type !== 'radar') throw new TypeError('雷达专属 API 仅适用于雷达图。') }
function assertChartBubbleType(type: ChartType): void { if (type !== 'bubble') throw new TypeError('气泡映射 API 仅适用于气泡图。') }
function chartGaugeValueFieldMapping(current: ChartSemanticOptions['mapping'], index: number, category: number): NonNullable<ChartSemanticOptions['mapping']> {
  validateChartSeriesField(index)
  return { ...current, gauge: { ...(current?.gauge ?? { labelIndex: category }), valueIndex: index } }
}
function chartAxisPatch(current: Partial<ChartAxisOptions> | undefined, patch: ChartNullablePatch<ChartAxisOptions>): ChartAxisOptions {
  return chartCartesianAxisPatch(current, patch)
}
