import type { PdfAnnotationColor } from './pdf-annotation-model.ts'

export type PdfChartKind = 'column' | 'line' | 'pie'
export interface PdfChartSeries {
  readonly name: string
  readonly values: readonly number[]
  readonly color?: PdfAnnotationColor
}
export interface PdfChartData {
  readonly kind: PdfChartKind
  readonly title: string
  readonly categories: readonly string[]
  readonly series: readonly PdfChartSeries[]
}

function label(value: unknown, allowEmpty = false): string {
  if (typeof value !== 'string' || value.length > 256 || new TextEncoder().encode(value).length > 256
    || /[\u0000-\u001f\u007f-\u009f]/u.test(value) || !allowEmpty && !value.trim()) {
    throw new TypeError('PDF 图表标题和标签须为单行文字。')
  }
  return value
}

export function normalizePdfChart(data: PdfChartData): PdfChartData {
  if (!data || !['column', 'line', 'pie'].includes(data.kind)
    || !Array.isArray(data.categories) || data.categories.length < 1 || data.categories.length > 64
    || !Array.isArray(data.series) || data.series.length < 1 || data.series.length > 8
    || data.kind === 'pie' && data.series.length !== 1) throw new TypeError('PDF 图表类型、分类或数据系列无效。')
  const categories = Object.freeze(Array.from(data.categories, value => label(value)))
  const series = Object.freeze(Array.from(data.series, (item: PdfChartSeries) => {
    if (!item || !Array.isArray(item.values) || item.values.length !== categories.length
      || !item.values.every(value => Number.isFinite(value) && Math.abs(value) <= 1e12)
      || data.kind === 'pie' && (item.values.some(value => value < 0) || !item.values.some(value => value > 0))) {
      throw new TypeError('请为每个分类填写有限数值。饼图需要非负值和至少一个正值。')
    }
    const color = item.color
    if (color !== undefined && (!Array.isArray(color) || color.length !== 3
      || !color.every(channel => Number.isFinite(channel) && channel >= 0 && channel <= 1))) throw new TypeError('PDF 图表颜色无效。')
    return Object.freeze({ name: label(item.name), values: Object.freeze([...item.values]),
      ...(color ? { color: Object.freeze([...color]) as PdfAnnotationColor } : {}) })
  }))
  return Object.freeze({ kind: data.kind, title: label(data.title, true), categories, series })
}

export function pdfChartFromTsv(kind: PdfChartKind, title: string, data: string, colors?: readonly PdfChartSeries[]): PdfChartData {
  if (data.length > 32768) throw new RangeError('PDF 图表数据超过输入限制。')
  const [header, ...rows] = data.trimEnd().split(/\r?\n/).map(line => line.split('\t'))
  if (!header || header.length < 2 || !rows.length || rows.some(row => row.length !== header.length)) {
    throw new TypeError('首行输入系列名称，每个分类占一行，使用制表符分列。')
  }
  return normalizePdfChart({ kind, title, categories: rows.map(row => row[0]!),
    series: header.slice(1).map((name, index) => ({ name, color: colors?.[index]?.color, values: rows.map(row => {
      const value = row[index + 1]!.trim()
      return value ? Number(value) : NaN
    }) })) })
}

export function pdfChartTsv(chart: PdfChartData): string {
  const header = ['分类', ...chart.series.map(item => item.name)]
  return [header, ...chart.categories.map((category, index) => [category, ...chart.series.map(item => item.values[index])])]
    .map(row => row.join('\t')).join('\n')
}
