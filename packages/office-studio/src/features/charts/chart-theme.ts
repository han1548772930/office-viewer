import type { ChartNativeTheme } from './chart-native-theme'

export interface ChartRenderTheme {
  tokenColors?: Readonly<Record<string, string>>
  backgroundColor?: string
  textColor?: string
  axisColor?: string
  splitLineColor?: string
  axisPointerLabelBackground?: string
  axisPointerLabelColor?: string
  palette?: string[]
  nativeTheme?: ChartNativeTheme
}

export function chartThemeName(value: unknown): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) throw new TypeError('图表主题名称无效。')
  return value
}
