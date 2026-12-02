import type { AxisPointerComponentOption, BarSeriesOption, BoxplotSeriesOption, CandlestickSeriesOption,
  DataZoomComponentOption, EChartsOption, FunnelSeriesOption, GaugeSeriesOption, GeoComponentOption, GraphSeriesOption,
  LineSeriesOption, MapSeriesOption, PieSeriesOption, RadarSeriesOption, ScatterSeriesOption,
  TimelineComponentOption, ToolboxComponentOption, XAxisComponentOption } from 'echarts'
import type { IEchartThemeAxisConfig, IEchartThemeContent } from './chart-theme-registry'

/** ECharts themes use component names and series families rather than a
 * top-level series array. Keep this adapter typed and runtime-local. */
export interface ChartNativeTheme {
  color?: string[]; backgroundColor?: string; textStyle?: EChartsOption['textStyle']
  title?: EChartsOption['title']; legend?: EChartsOption['legend']; tooltip?: EChartsOption['tooltip']
  axisPointer?: AxisPointerComponentOption; visualMap?: EChartsOption['visualMap']
  categoryAxis?: XAxisComponentOption; valueAxis?: XAxisComponentOption
  timeAxis?: XAxisComponentOption; logAxis?: XAxisComponentOption
  line?: Partial<LineSeriesOption>; scatter?: Partial<ScatterSeriesOption>; radar?: Partial<RadarSeriesOption>
  bar?: Partial<BarSeriesOption>; pie?: Partial<PieSeriesOption>; funnel?: Partial<FunnelSeriesOption>
  boxplot?: Partial<BoxplotSeriesOption>; candlestick?: Partial<CandlestickSeriesOption>
  graph?: Partial<GraphSeriesOption>; gauge?: Partial<GaugeSeriesOption>; map?: Partial<MapSeriesOption>; geo?: GeoComponentOption
  toolbox?: ToolboxComponentOption; timeline?: TimelineComponentOption; dataZoom?: DataZoomComponentOption
}
const numeric = (value: string | number | undefined, fallback = 1): number => value === undefined || value === '' ? fallback : Number(value)
function nativeAxis(source: IEchartThemeAxisConfig | undefined): XAxisComponentOption | undefined {
  if (!source) return undefined
  return { axisLine: { show: source.axisLineShow, lineStyle: { color: source.axisLineColor } },
    axisTick: { show: source.axisTickShow, lineStyle: { color: source.axisTickColor } },
    axisLabel: { show: source.axisLabelShow, color: source.axisLabelColor },
    splitLine: { show: source.splitLineShow, lineStyle: { color: [...source.splitLineColor] } },
    splitArea: { show: source.splitAreaShow, areaStyle: { color: [...source.splitAreaColor] } } }
}

/** Fixed IEchartThemeContent defaults, also handed to anonymous init/setTheme.
 * seriesCnt, axis names and version/name identify theme-editor metadata. */
export function chartNativeTheme(content: IEchartThemeContent): ChartNativeTheme {
  const axis = (kind: string) => nativeAxis(content.axisSeperateSetting
    ? content.axes.find(item => item.type === kind || item.type === `${kind}Axis`) ?? content.axes.find(item => item.type === 'all') ?? content.axes[0]
    : content.axes.find(item => item.type === 'all') ?? content.axes[0])
  const border = { borderColor: content.borderColor, borderWidth: numeric(content.borderWidth) }
  const symbol = { symbol: content.symbol, symbolSize: numeric(content.symbolSize, 6),
    itemStyle: { borderWidth: numeric(content.symbolBorderWidth) } }
  const pointerLine = { color: content.tooltipAxisColor, width: numeric(content.tooltipAxisWidth) }
  const mapStyle = { areaColor: content.mapAreaColor, borderColor: content.mapBorderColor, borderWidth: numeric(content.mapBorderWidth) }
  const mapEmphasis = { label: { color: content.mapLabelColorE },
    itemStyle: { areaColor: content.mapAreaColorE, borderColor: content.mapBorderColorE, borderWidth: numeric(content.mapBorderWidthE) } }
  return { color: [...content.color], backgroundColor: content.backgroundColor,
    ...(content.textColorShow ? { textStyle: { color: content.textColor } } : {}),
    title: { textStyle: { color: content.titleColor }, subtextStyle: { color: content.subtitleColor } },
    legend: { textStyle: { color: content.legendTextColor } },
    line: { ...symbol, smooth: content.lineSmooth, lineStyle: { width: numeric(content.lineWidth, 2) } },
    scatter: symbol, radar: { ...symbol, lineStyle: { width: numeric(content.lineWidth, 2) } },
    bar: { itemStyle: border }, pie: { itemStyle: border }, funnel: { itemStyle: border }, boxplot: { itemStyle: border },
    candlestick: { itemStyle: { color: content.kColor, color0: content.kColor0, borderColor: content.kBorderColor,
      borderColor0: content.kBorderColor0, borderWidth: numeric(content.kBorderWidth) } },
    graph: { ...symbol, lineStyle: { color: content.graphLineColor, width: numeric(content.graphLineWidth) },
      label: { color: content.markTextColor } },
    gauge: { title: { color: content.markTextColor } },
    map: { label: { color: content.mapLabelColor }, itemStyle: mapStyle, emphasis: mapEmphasis },
    geo: { label: { color: content.mapLabelColor }, itemStyle: mapStyle, emphasis: mapEmphasis },
    categoryAxis: axis('category'), valueAxis: axis('value'), timeAxis: axis('time'), logAxis: axis('log'),
    tooltip: { axisPointer: { lineStyle: pointerLine, crossStyle: pointerLine } },
    axisPointer: { lineStyle: pointerLine }, visualMap: { inRange: { color: content.visualMapColor ? [...content.visualMapColor] : [] } },
    toolbox: { iconStyle: { borderColor: content.toolboxColor }, emphasis: { iconStyle: { borderColor: content.toolboxEmphasisColor } } },
    timeline: { lineStyle: { color: content.timelineLineColor, width: numeric(content.timelineLineWidth) },
      itemStyle: { color: content.timelineItemColor, borderWidth: numeric(content.timelineItemBorderWidth) },
      emphasis: { itemStyle: { color: content.timelineItemColorE } }, label: { color: content.timelineLabelColor },
      checkpointStyle: { color: content.timelineCheckColor, borderColor: content.timelineCheckBorderColor,
        borderWidth: numeric(content.timelineItemBorderWidth) }, controlStyle: { color: content.timelineControlColor,
        borderColor: content.timelineControlBorderColor, borderWidth: numeric(content.timelineControlBorderWidth) } },
    dataZoom: { type: 'slider', backgroundColor: content.datazoomBackgroundColor, fillerColor: content.datazoomFillColor,
      dataBackground: { lineStyle: { color: content.datazoomDataColor }, areaStyle: { color: content.datazoomDataColor } },
      handleStyle: { color: content.datazoomHandleColor }, handleSize: content.datazoomHandleWidth,
      textStyle: { color: content.datazoomLabelColor } } }
}
