import { createBlankSheet, createCell, type CellScalar, type ChartModel, type ChartSemanticOptions, type SpreadsheetSheet } from '../domain/model.ts'
import { cloneModel } from '../domain/serialization.ts'
import { isChartType } from '../features/charts/chart-catalog.ts'
import { validateChartOptions } from '../features/charts/chart-options.ts'

export interface NativeChartDataProjection {
  helper: SpreadsheetSheet
  type: ChartModel['type']
  categoryField: number
  valueFields: number[]
  seriesToCategory: Record<number, number[]>
  options: ChartSemanticOptions
}

const MAX_ROWS = 250_000, MAX_FIELDS = 1_000, MAX_CELLS = 2_000_000, MAX_TEXT_BYTES = 32 * 1024 * 1024
function invalid(): never { throw new TypeError('CHART_NATIVE_DATA_INVALID') }
function object(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.getPrototypeOf(value) !== Object.prototype) invalid()
  const descriptors = Object.getOwnPropertyDescriptors(value)
  if (Object.getOwnPropertySymbols(value).length || Object.values(descriptors).some(field => !field.enumerable || !('value' in field))) invalid()
  return value as Record<string, unknown>
}
function list(value: unknown, maximum: number): unknown[] {
  if (!Array.isArray(value) || value.length > maximum || Object.keys(value).length !== value.length
    || Object.keys(value).some(key => !/^(0|[1-9]\d*)$/.test(key))) invalid()
  for (const key of Object.keys(value)) if (!('value' in Object.getOwnPropertyDescriptor(value, key)!)) invalid()
  return value
}
function integer(value: unknown, maximum: number): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value >= maximum) invalid()
  return value
}
function indices(value: unknown, fields: number): number[] {
  const result = list(value, fields).map(value => integer(value, fields))
  if (new Set(result).size !== result.length) invalid()
  return result
}
function columnLabel(index: number): string {
  let label = ''
  for (let remaining = index + 1; remaining; remaining = Math.floor((remaining - 1) / 26)) label = String.fromCharCode(65 + (remaining - 1) % 26) + label
  return label
}

/** The import-only Rust projection has one owner after hydration: ordinary
 * helper cells. Its formulas use the workbook's existing dependency engine. */
export function readNativeChartDataProjection(value: unknown, sheets: readonly SpreadsheetSheet[], key: string): NativeChartDataProjection | undefined {
  if (value === undefined || value === null) return undefined
  const source = object(value)
  if (source.projectedData === undefined) return undefined
  const data = object(source.projectedData)
  if (data.version !== 1 || !isChartType(data.kind)) invalid()
  const fields = list(data.fields, MAX_FIELDS)
  if (!fields.length) invalid()
  let textBytes = 0
  const scalar = (value: unknown): CellScalar => {
    if (value === null || typeof value === 'boolean' || typeof value === 'number' && Number.isFinite(value)) return value
    if (typeof value !== 'string' || value.length > 32_768) invalid()
    textBytes += value.length * 2
    if (textBytes > MAX_TEXT_BYTES) throw new RangeError('CHART_NATIVE_DATA_LIMIT')
    return value
  }
  for (const field of fields) { if (typeof field !== 'string') invalid(); scalar(field) }
  const records = list(data.records, MAX_ROWS)
  if ((records.length + 1) * fields.length > MAX_CELLS) throw new RangeError('CHART_NATIVE_DATA_LIMIT')
  const categoryField = integer(data.categoryField, fields.length), valueFields = indices(data.valueFields, fields.length)
  const seriesToCategory: Record<number, number[]> = {}
  for (const [field, categories] of Object.entries(object(data.seriesToCategory))) {
    if (!/^(0|[1-9]\d*)$/.test(field) || !valueFields.includes(integer(Number(field), fields.length))) invalid()
    seriesToCategory[Number(field)] = indices(categories, fields.length)
    if (!seriesToCategory[Number(field)]!.length) invalid()
  }
  const options = object(data.options) as ChartSemanticOptions
  validateChartOptions(options)
  const names = new Set(sheets.map(sheet => sheet.name.toLowerCase())), ids = new Set(sheets.map(sheet => sheet.id))
  let serial = 1, name = `__ov_native_chart_${serial}`, id = `native-chart-data-${key}-${serial}`
  while (names.has(name.toLowerCase()) || ids.has(id)) { serial++; name = `__ov_native_chart_${serial}`; id = `native-chart-data-${key}-${serial}` }
  const helper = createBlankSheet(name)
  helper.id = id; helper.visible = false; helper.showGridlines = false
  helper.rowCount = Math.max(2, records.length + 1); helper.columnCount = fields.length
  helper.cells = {}
  fields.forEach((field, col) => { helper.cells[`0:${col}`] = createCell(0, col, field as string) })
  records.forEach((record, index) => {
    const values = list(record, fields.length)
    if (values.length !== fields.length) invalid()
    values.forEach((value, col) => { const entry = scalar(value); if (entry !== null) helper.cells[`${index + 1}:${col}`] = createCell(index + 1, col, entry) })
  })
  const occupied = new Set<number>(), bindings: Record<string, unknown>[] = []
  for (const value of list(data.bindings, MAX_CELLS)) {
    const binding = object(value), fieldIndex = integer(binding.fieldIndex, fields.length)
    const targetStartRow = integer(binding.targetStartRow, records.length + 1)
    const count = integer(binding.count, MAX_ROWS + 1)
    if (!count || targetStartRow + count > records.length + 1 || targetStartRow === 0 && count !== 1
      || binding.blank !== 'gap' && binding.blank !== 'empty' || typeof binding.sourceSheetName !== 'string') invalid()
    const sourceSheet = sheets.find(sheet => sheet.name.toLowerCase() === (binding.sourceSheetName as string).toLowerCase())
    if (!sourceSheet) throw new TypeError('CHART_NATIVE_DATA_SOURCE_MISSING')
    const sourceStartRow = integer(binding.sourceStartRow, 1_048_576), sourceStartCol = integer(binding.sourceStartCol, 16_384)
    const sourceRowStep = integer(binding.sourceRowStep, 2), sourceColStep = integer(binding.sourceColStep, 2)
    if (sourceRowStep + sourceColStep > 1 || count > 1 && sourceRowStep + sourceColStep !== 1
      || sourceStartRow + (count - 1) * sourceRowStep >= 1_048_576 || sourceStartCol + (count - 1) * sourceColStep >= 16_384) invalid()
    const quoted = `'${sourceSheet.name.replaceAll("'", "''")}'`
    for (let index = 0; index < count; index++) {
      const row = targetStartRow + index, identity = row * fields.length + fieldIndex
      if (occupied.has(identity)) invalid()
      occupied.add(identity)
      const reference = `${quoted}!$${columnLabel(sourceStartCol + index * sourceColStep)}$${sourceStartRow + index * sourceRowStep + 1}`
      const cell = helper.cells[`${row}:${fieldIndex}`] ?? createCell(row, fieldIndex, binding.blank === 'gap' ? '#N/A' : '')
      cell.formula = `=IF(ISBLANK(${reference}),${binding.blank === 'gap' ? 'NA()' : '""'},${reference})`
      if (cell.value === '#N/A') { cell.dataType = 'error'; cell.cachedDataType = 'error' }
      helper.cells[`${row}:${fieldIndex}`] = cell
    }
    bindings.push({ fieldIndex, targetStartRow, count, sourceSheetId: sourceSheet.id, sourceStartRow, sourceStartCol, sourceRowStep, sourceColStep })
  }
  helper.metadata = { hiddenState: 'veryHidden', officeNativeChartData: { version: 1, chartId: key, bindings, empty: records.length === 0 } }
  return { helper, type: data.kind, categoryField, valueFields, seriesToCategory, options: cloneModel(options) }
}
