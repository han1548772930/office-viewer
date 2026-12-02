import type { ChartColor, ChartLabelPattern } from '../../domain/model'
import type { RenderRect } from '../../rendering/contracts'
import type { ChartAutomaticGradient } from './chart-auto-gradient'
import { chartColorChannels, isChartGradient } from './chart-color'
import { createChartColorPaint } from './chart-gradient'

/** Fixed wp reduces patterns to their mean paint and retains authored gradients. */
export function chartLabelBackground(background: ChartColor | ChartLabelPattern | undefined): ChartColor | undefined {
  if (background === undefined || typeof background === 'string' || isChartGradient(background)) return background
  const foreground = chartColorChannels(background.foregroundColor), base = chartColorChannels(background.backgroundColor)
  const percent = /^pct(\d+)$/.exec(background.preset), ratio = percent ? Math.min(100, Number(percent[1])) / 100 : 0.5
  const channels = base.map((channel, index) => channel + (foreground[index]! - channel) * ratio)
  return `rgba(${Math.round(channels[0]! * 255)}, ${Math.round(channels[1]! * 255)}, ${Math.round(channels[2]! * 255)}, ${channels[3]})`
}

export function chartLabelBackgroundPaint(background: ChartColor | undefined, bounds: RenderRect): ChartAutomaticGradient | undefined {
  if (!isChartGradient(background)) return undefined
  return createChartColorPaint(background, 1, bounds)
}
