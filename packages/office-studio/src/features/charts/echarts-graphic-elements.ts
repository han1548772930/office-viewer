import type { EChartsOption } from 'echarts'
import type { GraphicComponentOption as GraphicLooseOption } from 'echarts/components'

export type ChartGraphicComponentOption = Extract<GraphicLooseOption, { elements?: unknown[] }>
export type ChartGraphicElementOption = NonNullable<ChartGraphicComponentOption['elements']>[number]

/** ECharts accepts both a component wrapper and direct graphic elements. */
export function chartGraphicElements(option: Pick<EChartsOption, 'graphic'>): ChartGraphicElementOption[] {
  const graphic = option.graphic
  if (!graphic) return []
  const result: ChartGraphicElementOption[] = []
  for (const item of Array.isArray(graphic) ? graphic : [graphic]) {
    if ('elements' in item) result.push(...item.elements ?? [])
    else if ('type' in item) result.push(item as ChartGraphicElementOption)
  }
  return result
}
