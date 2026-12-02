import { shallowRef } from 'vue'
import type { ChartAxisOptions, ChartModel, ChartPointShape, ChartSemanticOptions } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { mergeChartOptions } from './chart-options'
import { validateChartColor } from './chart-color'
import type { ChartRenderTheme } from './chart-theme'
import { chartThemeName } from './chart-theme'
import { resolveChartType } from './chart-catalog'
import { CHART_POINT_SHAPES } from './chart-markers'
import { chartNativeTheme } from './chart-native-theme'
export { chartThemeName } from './chart-theme'

export interface IEchartThemeAxisConfig {
  type: string; name: string
  axisLineShow: boolean; axisLineColor: string
  axisTickShow: boolean; axisTickColor: string
  axisLabelShow: boolean; axisLabelColor: string
  splitLineShow: boolean; splitLineColor: string[]
  splitAreaShow: boolean; splitAreaColor: string[]
}
export interface IEchartThemeContent {
  seriesCnt: string; backgroundColor: string; titleColor: string; subtitleColor: string
  textColorShow: boolean; textColor: string; markTextColor: string; color: string[]
  borderColor: string; borderWidth: string | number; visualMapColor: string[]; legendTextColor: string
  kColor: string; kColor0: string; kBorderColor: string; kBorderColor0: string; kBorderWidth: string | number
  lineWidth: string | number; symbolSize: string | number; symbol: string; symbolBorderWidth: string | number
  lineSmooth: boolean; graphLineWidth: string | number; graphLineColor: string
  mapLabelColor: string; mapLabelColorE: string; mapBorderColor: string; mapBorderColorE: string
  mapBorderWidth: string | number; mapBorderWidthE: string | number
  mapAreaColor: string; mapAreaColorE: string; axes: IEchartThemeAxisConfig[]; axisSeperateSetting: boolean
  toolboxColor: string; toolboxEmphasisColor: string; tooltipAxisColor: string; tooltipAxisWidth: string | number
  timelineLineColor: string; timelineLineWidth: string | number; timelineItemColor: string; timelineItemColorE: string
  timelineCheckColor: string; timelineCheckBorderColor: string; timelineItemBorderWidth: string | number
  timelineControlColor: string; timelineControlBorderColor: string; timelineControlBorderWidth: string | number
  timelineLabelColor: string; datazoomBackgroundColor: string; datazoomDataColor: string; datazoomFillColor: string
  datazoomHandleColor: string; datazoomHandleWidth: string; datazoomLabelColor: string
}
export interface IEchartTheme { version: number | string; themeName: string; theme: IEchartThemeContent }
export type ChartThemePresentation = Pick<ChartModel, 'type' | 'theme' | 'palette' | 'options' | 'legend' | 'xAxis' | 'yAxis'>

function width(value: unknown, fallback: number, maximum = 100): number {
  if (value !== undefined && typeof value !== 'string' && typeof value !== 'number') throw new TypeError('图表主题线宽或标记尺寸必须是数值。')
  const result = value === undefined || value === '' ? fallback : Number(value)
  if (!Number.isFinite(result) || result < 0 || result > maximum) throw new RangeError('图表主题线宽或标记尺寸无效。')
  return result
}
function color(value: unknown): void { if (value !== undefined) validateChartColor(value) }
function validateTheme(value: IEchartTheme): void {
  if (!value || typeof value !== 'object' || !value.theme || typeof value.theme !== 'object'
    || !['string', 'number'].includes(typeof value.version)) throw new TypeError('图表主题定义无效。')
  chartThemeName(value.themeName)
  const content = value.theme
  if (!Array.isArray(content.color) || !content.color.length || content.color.length > 1000
    || !Array.isArray(content.axes) || content.axes.length > 16
    || content.visualMapColor !== undefined && (!Array.isArray(content.visualMapColor) || content.visualMapColor.length > 1000)) throw new RangeError('图表主题配色或坐标轴无效。')
  for (const [key, entry] of Object.entries(content)) {
    if (/Color(?:0|E)?$/.test(key) || ['color', 'visualMapColor'].includes(key)) {
      if (Array.isArray(entry)) entry.forEach(color); else color(entry)
    } else if (/(Width|Size)$/.test(key) && key !== 'datazoomHandleWidth') width(entry, 1, key === 'symbolSize' ? 256 : 100)
    else if (/(Show|Setting|Smooth)$/.test(key) && typeof entry !== 'boolean') throw new TypeError('图表主题开关无效。')
  }
  for (const axis of content.axes) {
    if (!axis || typeof axis.type !== 'string' || typeof axis.name !== 'string'
      || !Array.isArray(axis.splitLineColor) || !Array.isArray(axis.splitAreaColor)) throw new TypeError('图表主题坐标轴无效。')
    for (const [key, entry] of Object.entries(axis)) {
      if (/Color$/.test(key)) { if (Array.isArray(entry)) entry.forEach(color); else color(entry) }
      else if (/Show$/.test(key) && typeof entry !== 'boolean') throw new TypeError('图表主题坐标轴开关无效。')
    }
  }
}
function themeAxis(content: IEchartThemeContent, axis: ChartAxisOptions, category: boolean, date = false): ChartAxisOptions {
  const kind = axis.scaleType === 'log' ? 'log' : date ? 'time' : category ? 'category' : 'value'
  const source = content.axisSeperateSetting ? content.axes.find(item => item.type === kind || item.type === `${kind}Axis`)
    ?? content.axes.find(item => item.type === 'all') ?? content.axes[0] : content.axes.find(item => item.type === 'all') ?? content.axes[0]
  if (!source) return axis
  return { ...axis, line: { visible: source.axisLineShow, color: source.axisLineColor, ...axis.line },
    tick: { visible: source.axisTickShow, color: source.axisTickColor, ...axis.tick },
    label: { visible: source.axisLabelShow, color: source.axisLabelColor, ...axis.label },
    gridLine: { visible: source.splitLineShow, colors: [...source.splitLineColor], ...axis.gridLine },
    splitArea: { visible: source.splitAreaShow, colors: [...source.splitAreaColor], ...axis.splitArea } }
}
function themeOptions(content: IEchartThemeContent, chart: ChartThemePresentation): ChartSemanticOptions {
  const symbol = CHART_POINT_SHAPES.includes(content.symbol as ChartPointShape) ? content.symbol as ChartPointShape : undefined
  const family = resolveChartType(chart.type).family
  const result: ChartSemanticOptions = {
    appearance: { background: content.backgroundColor, font: content.textColorShow ? { color: content.textColor } : undefined },
    titleStyle: { color: content.titleColor }, subtitleStyle: { color: content.subtitleColor },
    allSeriesStyle: { border: { color: content.borderColor, width: width(content.borderWidth, 1) },
      point: { size: width(content.symbolSize, 6, 256), border: { width: width(content.symbolBorderWidth, 1) }, ...(symbol ? { shape: symbol } : {}) },
      label: { color: content.markTextColor } },
    axisPointer: { indicatorLineColor: content.tooltipAxisColor, indicatorLineWidth: width(content.tooltipAxisWidth, 1) },
  }
  if (family === 'line' || family === 'area' || family === 'radar' || family === 'combination') {
    result.allSeriesStyle!.border = { color: content.borderColor, width: width(content.lineWidth, 2) }
    result.area = { lineStyle: content.lineSmooth ? 'smooth' : 'line' }
  }
  if (chart.type === 'candlestick') result.candlestick = {
    rising: { color: content.kColor, border: { color: content.kBorderColor, width: width(content.kBorderWidth, 1) } },
    falling: { color: content.kColor0, border: { color: content.kBorderColor0, width: width(content.kBorderWidth, 1) } },
  }
  if (family === 'relation' || family === 'sankey' || family === 'chord') result.allSeriesStyle!.border = { color: content.graphLineColor, width: width(content.graphLineWidth, 1) }
  result.rightYAxis = themeAxis(content, chart.options?.rightYAxis ?? { scaleType: 'linear' }, false)
  result.rightXAxis = themeAxis(content, chart.options?.rightXAxis ?? { scaleType: 'linear' }, true)
  if (resolveChartType(chart.type).threeD) {
    const { scaleType: _scaleType, ...depth } = themeAxis(content, { scaleType: 'linear', ...chart.options?.depthAxis }, true)
    result.depthAxis = depth
  }
  return mergeChartOptions(result, chart.options) ?? result
}

/** Themes belong to one runtime. The retained definition is detached from the
 * caller; resolving defaults never changes authors, revisions or savepoints. */
export class ChartThemeRegistry {
  readonly revision = shallowRef(0)
  private readonly themes = new Map<string, IEchartTheme>()
  private disposed = false
  registerTheme(name: string, theme: IEchartTheme): void {
    if (this.disposed) throw new Error('图表主题宿主已释放。')
    chartThemeName(name); validateTheme(theme)
    this.themes.set(name, cloneModel(theme)); this.revision.value++
  }
  getTheme(name: string): IEchartTheme | undefined {
    const theme = this.themes.get(name)
    return theme ? cloneModel(theme) : undefined
  }
  resolve<T extends ChartThemePresentation>(chart: T, fallback: ChartRenderTheme = {}): { chart: T; theme: ChartRenderTheme } {
    this.revision.value
    const definition = chart.theme && this.themes.get(chart.theme)
    if (!definition) return { chart, theme: fallback }
    const content = definition.theme, theme = { ...fallback, backgroundColor: content.backgroundColor,
      ...(content.textColorShow ? { textColor: content.textColor } : {}),
      axisColor: content.axes[0]?.axisLineColor, splitLineColor: content.axes[0]?.splitLineColor[0],
      nativeTheme: chartNativeTheme(content),
      palette: chart.type === 'heatmap' && content.visualMapColor?.length ? content.visualMapColor : content.color }
    const presentation = { ...chart, options: themeOptions(content, chart),
      legend: { ...chart.legend, font: { color: content.legendTextColor, ...chart.legend?.font } },
      xAxis: chart.xAxis ? themeAxis(content, chart.xAxis, chart.type !== 'scatter' && chart.type !== 'bubble', chart.options?.mapping?.useDateAxis) : chart.xAxis,
      yAxis: chart.yAxis ? themeAxis(content, chart.yAxis, false) : chart.yAxis }
    return { chart: presentation, theme }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.themes.clear(); this.revision.value++ }
}
