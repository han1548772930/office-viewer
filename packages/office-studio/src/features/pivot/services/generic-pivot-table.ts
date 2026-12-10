import {
  createBlankWorkbook, createCell, type CellScalar, type PivotAggregation, type PivotFieldArea, type PivotRecordSelection,
  type PivotFieldModel, type PivotTableModel, type PivotTableOptions, type WorkbookModel,
} from '../../../domain/model.ts'
import { cloneModel } from '../../../domain/serialization.ts'
import { randomId } from '../../../api/model-utils.ts'
import { parseTimelineDate } from '../../slicer/timeline-date.ts'
import { getRecordValueKey, pivotRecordScalar, type RecordValue } from '../../../domain/record-value.ts'
import { sheetCellRecordValue } from '../../sheet-workbench/sheet-record-value.ts'
import { formatSheetValue } from '../../sheet-workbench/sheet-number-format.ts'
import { pivotTablePageLayout } from './pivot-table-layout-options.ts'
import {
  calculatePivotReport, createDetachedPivotReport, getPivotSourceFieldItems, pivotFieldIds, PIVOT_AGGREGATIONS,
  removePivotFields, resetPivotFields, setPivotField, setPivotFieldSetting, setPivotLabelFilter, setPivotOptions,
  setPivotRecordSelection,
} from './pivot-engine.ts'
import { compilePivotRecordSelection, normalizePivotNumericFilterOperator, normalizePivotRecordSelection, normalizePivotValueFilter,
  testPivotNumericFilter, type PivotNumericFilterOperator } from './pivot-filter-predicate.ts'
import {
  normalizePivotTableArea, normalizePivotTableLayout, PivotTableLayouts, readPivotTableSourceFields,
  type PivotTableFieldAreaInput, type PivotTableLayoutInput,
} from './pivot-table-configuration.ts'

export type GenericPivotCell = CellScalar | Date
export type GenericPivotSourceData = readonly [readonly string[], ...Array<readonly GenericPivotCell[]>]
export interface GenericPivotDataManager {
  getRangeData(source: GenericPivotSourceData): { header: readonly string[]; data: readonly (readonly GenericPivotCell[])[] }
  compileRecordFilter?(selection: PivotRecordSelection): (value: RecordValue) => boolean
}

export type GenericPivotDimensionInfo = Partial<Record<PivotFieldArea, string[]>>
export interface GenericPivotCubeOptions {
  showRowGrandTotal?: boolean
  showRowSubTotal?: boolean
}

export type GenericPivotFilterOptions =
  | { type: 3; list: string[]; isAll?: boolean }
  | { type: 1; operator: PivotNumericFilterOperator; expected: number | [number, number] }
  | { type: 4; selection: PivotRecordSelection }
export const PivotSubtotalTypes = Object.freeze({ average: 1, count: 2, countNums: 3, max: 4, min: 5, product: 6,
  stdDev: 7, stdDevp: 8, sum: 9, var: 10, varp: 11 } as const)
export type PivotSubtotalInput = PivotAggregation | typeof PivotSubtotalTypes[keyof typeof PivotSubtotalTypes]
export const PivotFilterTypes = Object.freeze({ CustomFilter: 1, ValueFilter: 2, ManualFilter: 3, RecordFilter: 4 } as const)

export function normalizePivotSubtotal(value: PivotSubtotalInput): PivotAggregation {
  const aggregation = typeof value === 'number' && Number.isSafeInteger(value) ? PIVOT_AGGREGATIONS[value - 1] : value
  if (!aggregation || typeof aggregation !== 'string' || !PIVOT_AGGREGATIONS.includes(aggregation)) throw new TypeError('Invalid pivot subtotal')
  return aggregation
}

export class DefaultDataFieldManager implements GenericPivotDataManager {
  getRangeData([header, ...data]: GenericPivotSourceData) { return { header, data } }
  compileRecordFilter(selection: PivotRecordSelection): (value: RecordValue) => boolean {
    const test = compilePivotRecordSelection(selection)
    return value => test(pivotRecordScalar(value), value)
  }
}

const defaultDataManager = new DefaultDataFieldManager()

function copySource([header, ...data]: GenericPivotSourceData): GenericPivotSourceData {
  return [[...header], ...data.map(row => row.map(value => value instanceof Date ? new Date(value.getTime()) : value))]
}

/** Generic reports project through the same engine without reserving workbook cells or history. */
export class FGenericPivotTable {
  private readonly workbook: WorkbookModel
  private readonly report: PivotTableModel
  private readonly fields: ReturnType<typeof readPivotTableSourceFields>
  private source: GenericPivotSourceData
  private readonly recordCount: number
  private removed = false

  private readonly manager: GenericPivotDataManager;
  constructor(data: GenericPivotSourceData, manager: GenericPivotDataManager = defaultDataManager) {
    this.manager = manager;
    
    if (!Array.isArray(data) || !Array.isArray(data[0])) throw new TypeError('Pivot source requires a header row')
    this.source = copySource(data)
    const { header, data: records } = manager.getRangeData(manager === defaultDataManager ? this.source : copySource(this.source))
    if (!header.length || header.length > 16_384 || header.some(value => typeof value !== 'string') || records.length >= 1_048_576) {
      throw new RangeError('Invalid generic pivot source dimensions')
    }
    this.recordCount = records.length
    const workbook = this.workbook = createBlankWorkbook()
    const unitId = workbook.id = randomId('generic-pivot-workbook'), sheet = workbook.sheets[0]!
    sheet.columnCount = header.length
    sheet.rowCount = Math.max(2, records.length + 1)
    const isoDates = new Set((records[0] ?? []).flatMap((value, col) => typeof value === 'string'
      && /^\d{4}-\d{2}-\d{2}(?:[Tt ]|$)/.test(value) && parseTimelineDate(value, false) ? [col] : []))
    header.forEach((value, col) => { sheet.cells[`0:${col}`] = createCell(0, col, value) })
    records.forEach((record, index) => {
      if (!Array.isArray(record) || record.length > header.length) throw new RangeError('Invalid generic pivot source row')
      record.forEach((value: GenericPivotCell, col: number) => {
        const row = index + 1
        if (value === null || value === undefined) return
        const date = value instanceof Date ? value.toISOString() : typeof value === 'string' && isoDates.has(col) ? value : undefined
        const serial = date === undefined ? undefined : parseTimelineDate(date, workbook.date1904)?.serial
        if (value instanceof Date && serial === undefined) throw new RangeError('Generic pivot date exceeds Office calendar bounds')
        if (serial !== undefined) {
          const cell = createCell(row, col, serial)
          cell.dataType = 'date'
          cell.style.numberFormat = 'yyyy-mm-dd hh:mm:ss'
          sheet.cells[`${row}:${col}`] = cell
        } else {
          if (typeof value !== 'string' && typeof value !== 'boolean' && (typeof value !== 'number' || !Number.isFinite(value))) {
            throw new TypeError('Pivot source cells require strings, numbers, booleans, dates or null')
          }
          sheet.cells[`${row}:${col}`] = createCell(row, col, value)
        }
      })
    })
    this.report = createDetachedPivotReport(workbook, { unitId, subUnitId: sheet.id, sheetName: sheet.name,
      range: { startRow: 0, endRow: sheet.rowCount - 1, startColumn: 0, endColumn: header.length - 1 } },
    { unitId, subUnitId: sheet.id, row: 0, col: 0 })
    this.fields = readPivotTableSourceFields(workbook, this.report)
  }

  addFieldWithName(name: string, area: PivotTableFieldAreaInput): PivotFieldModel {
    const field = this.addField(name, normalizePivotTableArea(area))
    return cloneModel(field)
  }

  addFilterFieldWithName(name: string, options: GenericPivotFilterOptions): PivotFieldModel {
    const source = this.sourceField(name)
    if (options.type === PivotFilterTypes.ManualFilter) {
      if (!Array.isArray(options.list) || options.list.some(value => typeof value !== 'string')) throw new TypeError('Invalid generic pivot manual filter')
      const field = this.addField(name, 'filter')
      setPivotLabelFilter(this.workbook, this.report, field.id, options.isAll ? null : options.list, 'deferred')
      return cloneModel(field)
    }
    if (options.type === PivotFilterTypes.RecordFilter) {
      const selection = normalizePivotRecordSelection(options.selection)
      const test = this.manager.compileRecordFilter?.(selection)
      const matching = new Map<string, RecordValue>()
      if (test) {
        const sheet = this.workbook.sheets[0]!
        for (let row = 1; row <= this.recordCount; row++) {
          const value = sheetCellRecordValue(sheet.cells[`${row}:${source.sourceColumn}`], this.workbook.date1904)
          if (test(value)) matching.set(getRecordValueKey(value), value)
        }
      }
      const field = this.addField(name, 'filter')
      setPivotRecordSelection(this.workbook, this.report, field.id, test ? { mode: 'include', values: [...matching.values()] } : selection, 'deferred')
      return cloneModel(field)
    }
    if (options.type !== PivotFilterTypes.CustomFilter) throw new TypeError('Invalid generic pivot numeric filter')
    const operator = normalizePivotNumericFilterOperator(options.operator)
    const [expected, expected2] = Array.isArray(options.expected) ? options.expected : [options.expected]
    const filter = normalizePivotValueFilter({ operator, expected, expected2, valueFieldId: source.id })
    const items = getPivotSourceFieldItems(this.workbook, this.report, source.id)
      .filter(value => typeof value === 'number' && testPivotNumericFilter(value, filter))
    const field = this.addField(name, 'filter')
    setPivotRecordSelection(this.workbook, this.report, field.id, { mode: 'include', values: items }, 'deferred')
    return cloneModel(field)
  }

  addValueFieldWithName(name: string, options?: { subtotal?: PivotSubtotalInput; format?: string }): PivotFieldModel {
    const subtotal = options?.subtotal === undefined ? undefined : normalizePivotSubtotal(options.subtotal)
    if (options?.format !== undefined && typeof options.format !== 'string') throw new TypeError('Invalid pivot value format')
    const field = this.addField(name, 'value')
    if (subtotal || options?.format !== undefined) setPivotFieldSetting(this.workbook, this.report, field.id, {
      subtotalType: subtotal, format: options?.format,
    }, 'deferred')
    return cloneModel(field)
  }

  removeFieldWithName(name: string): void {
    const source = this.sourceField(name)
    removePivotFields(this.workbook, this.report, this.report.fields.filter(field => field.sourceFieldId === source.id).map(field => field.id), 'deferred')
  }

  getResultByCalculate(config: GenericPivotCubeOptions = {}): { dataArr: CellScalar[][]; dataArrWithSplit: CellScalar[][][] } {
    this.assertActive()
    if (!this.recordCount) return { dataArr: [], dataArrWithSplit: [] }
    const calculated = calculatePivotReport(this.workbook, this.report)
    // Generic cubes return the data table, without the workbench's page filters.
    const pageRows = pivotTablePageLayout(this.report.fields, this.report.options).rows
    const tableWidth = (calculated.columnAxis.at(-1)?.index ?? -1) + 1
    const headers = calculated.values.slice(pageRows ? pageRows + 1 : 0, calculated.headerRows).map(row => row.slice(0, tableWidth))
    const dataArr = [...headers], dataArrWithSplit: CellScalar[][][] = []
    let block: CellScalar[][] = []
    const appendBlock = () => {
      if (block.length) dataArrWithSplit.push([...headers.map(row => [...row]), ...block])
      block = []
    }
    for (const entry of calculated.rowAxis) {
      const included = entry.kind !== 'subtotal' && entry.kind !== 'grand-total'
        || entry.kind === 'subtotal' && config.showRowSubTotal === true
        || entry.kind === 'grand-total' && config.showRowGrandTotal === true
      if (included) {
        const row = calculated.values[entry.index]!.slice(0, tableWidth).map((value, col) => {
          const pattern = calculated.numberFormats[`${entry.index}:${col}`]
          return pattern && value !== null
            ? formatSheetValue(value, pattern, this.workbook.date1904) ?? value : value
        })
        dataArr.push(row)
        block.push([...row])
      }
      if (entry.kind === 'subtotal' || entry.kind === 'grand-total' && included) appendBlock()
    }
    appendBlock()
    return { dataArr, dataArrWithSplit }
  }

  getNameWithColumnIndex(index: number): string | undefined { return this.sourceFields()[index]?.name }
  getFieldDataTypeByColumnIndex(index: number): number | undefined { return this.sourceFields()[index]?.fieldDataType }
  getFieldDataTypeByFieldName(name: string): number | undefined { return this.sourceFields().find(field => field.name === name)?.fieldDataType }
  getDimensionInfo(): GenericPivotDimensionInfo | undefined {
    this.assertActive()
    if (!this.report.fields.length) return undefined
    const result: GenericPivotDimensionInfo = {}
    for (const area of ['row', 'column', 'filter', 'value'] as const) {
      const names = this.report.fields.filter(field => field.area === area).sort((a, b) => a.position - b.position).map(field => field.name)
      if (names.length) result[area] = names
    }
    return result
  }

  getPivotSourceData(): GenericPivotSourceData { this.assertActive(); return copySource(this.source) }
  reset(): void { this.assertActive(); resetPivotFields(this.workbook, this.report, undefined, 'deferred') }
  resetDimension(area: PivotTableFieldAreaInput): void {
    this.assertActive()
    resetPivotFields(this.workbook, this.report, normalizePivotTableArea(area), 'deferred')
  }
  getLayout(): typeof PivotTableLayouts[keyof typeof PivotTableLayouts] {
    this.assertActive()
    return PivotTableLayouts[this.report.options.layout ?? 'tabular']
  }
  setLayout(layout: PivotTableLayoutInput): void { this.setOptions({ layout: normalizePivotTableLayout(layout) }) }
  setOptions(options: Partial<PivotTableOptions>): void {
    this.assertActive()
    setPivotOptions(this.workbook, this.report, options, 'deferred')
  }
  remove(): void {
    if (this.removed) return
    this.reset()
    this.workbook.sheets[0]!.cells = {}
    this.source = [[]]
    this.removed = true
  }

  private assertActive(): void {
    if (this.removed) throw new Error('Generic pivot report has been removed')
  }
  private sourceFields() {
    this.assertActive()
    return this.fields
  }
  private sourceField(name: string) {
    const field = this.sourceFields().find(item => item.name === name)
    if (!field) throw new Error(`Pivot source field not found: ${name}`)
    return field
  }
  private addField(name: string, area: PivotFieldArea): PivotFieldModel {
    const source = this.sourceField(name), fields = pivotFieldIds(this.report, area)
    setPivotField(this.workbook, this.report, source.id, area, fields.length, 'deferred', null)
    const id = pivotFieldIds(this.report, area).at(-1)
    return this.report.fields.find(field => field.id === id)!
  }
}
