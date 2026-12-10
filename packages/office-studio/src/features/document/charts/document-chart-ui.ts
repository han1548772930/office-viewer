import type { CellScalar, ChartType } from '../../../domain/model.ts'
import type { DocumentChartData, DocumentDrawingChartDTO } from '../../../domain/document-charts.ts'
import type { DocumentSelection } from '../model/document-model.ts'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host.ts'
import { DOCUMENT_CHART_MAX_CELLS, DOCUMENT_CHART_MAX_FIELDS, DOCUMENT_CHART_MAX_ROWS, normalizeDocumentChartData } from './document-chart-model.ts'

export interface DocumentChartUiInsertRange {
  startOffset: number
  endOffset: number
  collapsed: boolean
  direction?: 'none' | 'forward' | 'backward'
  segmentId?: string
  segmentPage?: number
  isActive?: boolean
  rangeType?: 'TEXT' | 'RECT'
}
export interface DocumentChartUiTarget {
  kind: 'insert' | 'edit'
  chart?: DocumentDrawingChartDTO
  host?: DocumentAuxiliaryBlockHost
  selection?: DocumentSelection
  /** Ephemeral stream boundary for a new paragraph after the last block. */
  insertAfterBlockId?: string
}
/** Formula cells are value candidates before the existing Worker has calculated
 * their cached scalars. The calculation engine remains authoritative. */
export function documentChartUiValueFields(data: DocumentChartData): number[] {
  return data.fields.map((_, index) => index).filter(index =>
    (index !== 0 || data.fields.length === 1) && data.records.some((record, row) =>
      typeof record[index] === 'number' || !!data.cells?.[`${row + 1}:${index}`]?.formula))
}
/** The shipped starter headers give these fields explicit roles. Numeric
 * hierarchy labels and graph endpoints are not measures. Custom matrices keep
 * their authored fields and use the existing mapping controls. */
export function documentChartUiStarterBinding(type: ChartType, data: DocumentChartData):
  Pick<DocumentDrawingChartDTO, 'categoryField' | 'valueFields' | 'options'> {
  switch (type) {
    case 'treemap':
    case 'sunburst': return { categoryField: 0, valueFields: [2], options: { mapping: { hierarchyIndexes: [0, 1] } } }
    case 'candlestick': return { categoryField: 0, valueFields: [1, 2, 3, 4], options: {
      mapping: { candlestick: { openIndex: 1, highIndex: 2, lowIndex: 3, closeIndex: 4 } } } }
    case 'chord': return { categoryField: 0, valueFields: [2], options: {
      mapping: { chord: { sourceIndex: 0, targetIndex: 1, valueIndex: 2 } } } }
    case 'gauge': return { categoryField: 0, valueFields: [1], options: { mapping: { gauge: { labelIndex: 0, valueIndex: 1 } } } }
    case 'histogram': return { categoryField: 0, valueFields: [0] }
    default: return { categoryField: 0, valueFields: documentChartUiValueFields(data) }
  }
}
/** Parse a dialog matrix, using the fixed release's delimiter, scalar
 * and formula-comma semantics. File import stays in its Worker parser. */
export function parseDocumentChartUiTableText(text: string): DocumentChartData {
  const source = text.replace(/\r\n?/g, '\n').trim()
  // One empty field is an editable UI placeholder for the empty matrix, not
  // a persisted chart. The submit path reports the same empty-data failure.
  if (!source) return normalizeDocumentChartData({ fields: [''], records: [] })
  const delimiter = source.includes('\t') ? '\t' : ',', rows: CellScalar[][] = []
  let width = 0, start = 0, header: CellScalar[] | undefined
  const scalar = (value: string): CellScalar => {
    const trimmed = value.trim()
    if (!trimmed) return null
    if (trimmed.startsWith('=')) return trimmed
    if (/^(?:true|false)$/i.test(trimmed)) return trimmed.toLowerCase() === 'true'
    if (/^-?(?:\d+|\d*\.\d+)$/.test(trimmed)) {
      const number = Number(trimmed)
      if (!Number.isFinite(number)) throw new RangeError('图表数据包含非有限数值。')
      return number
    }
    return trimmed
  }
  while (start <= source.length) {
    const end = source.indexOf('\n', start), line = source.slice(start, end < 0 ? source.length : end)
    start = end < 0 ? source.length + 1 : end + 1
    const row: CellScalar[] = []; let value = '', quoted = false, parentheses = 0
    const pushCell = () => {
      if (row.length >= DOCUMENT_CHART_MAX_FIELDS) throw new RangeError('图表数据源超出预算或字段无效。')
      row.push(scalar(value)); value = ''
    }
    for (let index = 0; index < line.length; index++) {
      const character = line[index]!
      if (character === '"') {
        if (quoted && line[index + 1] === '"') { value += '"'; index++ }
        else quoted = !quoted
      } else if (quoted) value += character
      else {
        if (value.startsWith('=')) {
          if (character === '(') parentheses++
          else if (character === ')' && parentheses) parentheses--
        }
        if (character === delimiter && !parentheses) pushCell()
        else value += character
      }
    }
    pushCell(); width = Math.max(width, row.length)
    if (!header) header = row
    else if (row.some(value => value !== null)) rows.push(row)
    if (rows.length > DOCUMENT_CHART_MAX_ROWS || rows.length * width > DOCUMENT_CHART_MAX_CELLS) {
      throw new RangeError('图表数据源超出预算或字段无效。')
    }
  }
  const records = rows.map(row => Array.from({ length: width }, (_, index) => row[index] ?? null)),
    cells: NonNullable<DocumentChartData['cells']> = {}
  for (const [row, record] of records.entries()) for (const [column, value] of record.entries()) {
    if (typeof value === 'string' && value.startsWith('=') && value.length > 1) cells[`${row + 1}:${column}`] = { formula: value }
  }
  return normalizeDocumentChartData({ fields: Array.from({ length: width }, (_, index) => header![index] == null ? '' : String(header![index])),
    records, ...(Object.keys(cells).length ? { cells } : {}) })
}
/** Small starter matrices are UI defaults verified in the 1.6.3 release. */
export function documentChartUiStarterData(type: ChartType,
  translate: (key: string, fallback: string) => string = (_key, fallback) => fallback): DocumentChartData {
  const common = { fields: ['Category', 'Value'], records: [['A', 12], ['B', 18], ['C', 9]] }
  const label = (key: string, fallback: string) => translate(`docs-chart-ui.${key}`, fallback)
  switch (type) {
    case 'candlestick': return normalizeDocumentChartData({ fields: [label('common.category', 'Category'), label('candlestick.open', 'Open'),
      label('candlestick.high', 'High'), label('candlestick.low', 'Low'), label('candlestick.close', 'Close')],
      records: [[1, 10, 14, 8, 12], [2, 12, 15, 9, 10], [3, 11, 13, 9, 11]] })
    case 'histogram': return normalizeDocumentChartData({ fields: [label('common.valueField', 'Value field')], records: [[1], [2], [2], [3], [5], [8]] })
    case 'treemap': return normalizeDocumentChartData({ fields: ['A', 'B', 'C'],
      records: [['US', 'Software', 24], ['US', 'Hardware', 16], ['UA', 'Software', 12], ['UA', 'Hardware', 20]] })
    case 'sunburst': return normalizeDocumentChartData({ fields: [`${label('sunburst.hierarchy', 'Hierarchy')} 1`, `${label('sunburst.hierarchy', 'Hierarchy')} 2`, label('common.value', 'Value')],
      records: [[1, 1, 32], [1, 2, 18], [2, '', 14], [3, 1, 16], [3, 2, 10]] })
    case 'gauge': return normalizeDocumentChartData({ fields: [label('common.label', 'Label'), label('common.value', 'Value')], records: [[1, 72]] })
    case 'chord': return normalizeDocumentChartData({ fields: [label('chord.source', 'Source'), label('chord.target', 'Target'), label('common.value', 'Value')],
      records: [[1, 2, 18], [2, 3, 12], [3, 4, 8], [4, 1, 6], [2, 4, 5]] })
    default: return normalizeDocumentChartData(common)
  }
}
