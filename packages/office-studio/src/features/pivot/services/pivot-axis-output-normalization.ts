import type { CellScalar, PivotAxisOutputEntry, PivotTableModel } from '../../../domain/model.ts'

const record = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined
const scalar = (value: unknown): value is CellScalar => value === null || typeof value === 'string'
  || typeof value === 'boolean' || typeof value === 'number' && Number.isFinite(value)

/** Restore bounded derived metadata; missing axes are calculated when needed. */
export function normalizePivotAxisOutput(value: unknown, pivot: PivotTableModel): PivotTableModel['axisOutput'] {
  const raw = record(value), range = pivot.outputRange
  if (!raw || !range) return
  if (![range.startRow, range.startCol, range.endRow, range.endCol].every(index => Number.isSafeInteger(index) && index >= 0)
    || range.endRow < range.startRow || range.endCol < range.startCol || range.endRow >= 1_048_576 || range.endCol >= 16_384) return
  const height = range.endRow - range.startRow + 1, width = range.endCol - range.startCol + 1
  const sourceRows = Math.max(1, pivot.source.range.endRow - pivot.source.range.startRow)
  const headerRows = raw.headerRows
  if (headerRows !== undefined && (typeof headerRows !== 'number' || !Number.isSafeInteger(headerRows)
    || headerRows < 0 || headerRows > height)) return
  const ids = new Set(pivot.fields.map(field => field.id))
  const values = new Set(pivot.fields.filter(field => field.area === 'value').map(field => field.id))
  function axis(input: unknown, limit: number): PivotAxisOutputEntry[] | undefined {
    if (input === undefined) return []
    if (!Array.isArray(input) || input.length > limit) return
    const result: PivotAxisOutputEntry[] = [], indices = new Set<number>()
    for (const item of input) {
      const entry = record(item)
      if (!entry || typeof entry.index !== 'number' || !Number.isSafeInteger(entry.index) || entry.index < 0 || entry.index >= limit
        || indices.has(entry.index) || typeof entry.kind !== 'string' || !['detail', 'header', 'collapsed', 'subtotal', 'grand-total'].includes(entry.kind)
        || typeof entry.level !== 'number' || !Number.isSafeInteger(entry.level) || entry.level < -1 || entry.level > pivot.fields.length
        || !Array.isArray(entry.labels) || entry.labels.length > pivot.fields.length || !entry.labels.every(scalar)
        || entry.fieldId !== undefined && (typeof entry.fieldId !== 'string' || !ids.has(entry.fieldId))
        || entry.valueFieldId !== undefined && (typeof entry.valueFieldId !== 'string' || !values.has(entry.valueFieldId))) return
      const filters = record(entry.fieldFilters), members = record(entry.fieldMembers)
      if (!filters || !members || Object.entries(filters).some(([id, item]) => !ids.has(id) || !scalar(item))
        || Object.entries(members).some(([id, items]) => !ids.has(id) || !Array.isArray(items) || items.length > sourceRows || !items.every(scalar))) return
      indices.add(entry.index)
      result.push({ index: entry.index, kind: entry.kind as PivotAxisOutputEntry['kind'], level: entry.level,
        labels: [...entry.labels], fieldFilters: { ...filters } as Record<string, CellScalar>,
        fieldMembers: Object.fromEntries(Object.entries(members).map(([id, items]) => [id, [...items as CellScalar[]]])),
        ...(typeof entry.fieldId === 'string' ? { fieldId: entry.fieldId } : {}),
        ...(typeof entry.valueFieldId === 'string' ? { valueFieldId: entry.valueFieldId } : {}) })
    }
    return result.sort((left, right) => left.index - right.index)
  }
  if (headerRows === undefined && raw.rowAxis === undefined && raw.columnAxis === undefined) return
  const rowAxis = axis(raw.rowAxis, height), columnAxis = axis(raw.columnAxis, width)
  if (!rowAxis || !columnAxis) return
  if (typeof headerRows === 'number' && rowAxis.some(entry => entry.index < headerRows)) return
  return { rowAxis, columnAxis, ...(typeof headerRows === 'number' ? { headerRows } : {}) }
}
