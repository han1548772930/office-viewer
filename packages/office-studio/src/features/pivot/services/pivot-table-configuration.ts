import type {
  PivotAggregation, PivotCollapseInfo, PivotDateFilter, PivotFieldArea, PivotFieldFilter, PivotFieldModel,
  PivotLabelConditionFilter, PivotRecordSelection, PivotShowDataAsInfo, PivotSortDirection, PivotTableModel,
  PivotTableOptions, SpreadsheetCell, WorkbookModel,
} from '../../../domain/model.ts'
import { cloneModel } from '../../../domain/serialization.ts'
import { equivalentModelData } from '../../../platform/commands/model-equivalence.ts'
import { normalizeTimelineDateCondition, normalizeTimelineDateRange } from '../../slicer/timeline-date-filter.ts'
import { sheetCellRecordValue } from '../../sheet-workbench/sheet-record-value.ts'
import type { ITimelineDateCondition, ITimelineRange } from '../../../domain/timeline-filters.ts'
import { normalizePivotCollapseInfo } from './pivot-axis-state.ts'
import {
  getPivotSourceFields, PIVOT_AGGREGATIONS, refreshPivotTable, setPivotFieldSetting, setPivotOptions,
  type PivotTableSourceInput,
} from './pivot-engine.ts'
import { hasPivotMultipleFilters, normalizePivotDateFilter, normalizePivotLabelConditionFilter, normalizePivotRecordSelection,
  normalizePivotNumericFilterOperator, normalizePivotValueFilter, type PivotNumericFilterOperator } from './pivot-filter-predicate.ts'
import { assertPivotReportReadPermission } from './pivot-report-permissions.ts'
import { getPivotValuesPosition, normalizePivotValuePositionInput, PIVOT_VALUE_POSITIONS } from './pivot-values-position.ts'

export const PivotTableFieldAreas = Object.freeze({ Column: 1, Row: 2, Value: 3, Filter: 4, Hidden: 5 } as const)
export type PivotTableFieldAreaInput = PivotFieldArea | typeof PivotTableFieldAreas[keyof typeof PivotTableFieldAreas]
export const PivotTableLayouts = Object.freeze({ compact: 1, outline: 2, tabular: 3 } as const)
export type PivotTableLayoutInput = keyof typeof PivotTableLayouts | typeof PivotTableLayouts[keyof typeof PivotTableLayouts]
type PivotTableLayoutCode = typeof PivotTableLayouts[keyof typeof PivotTableLayouts]

export interface PivotTableFieldSetting {
  id: string
  dataFieldId: string
  sourceName: string
  displayName?: string
  format?: string
}

export interface PivotTableDimensionSetting extends PivotTableFieldSetting {
  sortInfo?: { type: PivotSortDirection }
  filterInfo?: { type: 3; list: string[]; partialItems?: string[]; isAll?: boolean } | { type: 4; selection: PivotRecordSelection; groupedItems?: string[]; partialItems?: string[]; selectedItems?: string[] }
  conditionFilter?: ({ type: 1 } & (PivotDateFilter | PivotLabelConditionFilter)) | { type: 4; dateRange: ITimelineRange; dateCondition?: ITimelineDateCondition }
  /** Source-typed date rule used when a Timeline owns the condition. */
  timelineDateCondition?: ITimelineDateCondition
}

export interface PivotTableMeasureSetting extends PivotTableFieldSetting {
  subtotal: PivotAggregation
  showDataAs?: PivotShowDataAsInfo
}

export interface PivotTableValueFilterRule {
  type: 2
  operator: PivotNumericFilterOperator
  expected: number | [number, number]
  valueFieldId: string
}

export interface PivotTableFieldsConfig {
  dimension: Record<string, PivotTableDimensionSetting>
  measure: Record<string, PivotTableMeasureSetting>
  valueFields: string[]
  filterFields: string[]
  rowFields: string[]
  columnFields: string[]
  hiddenFields: string[]
  valueIndex: number
  valuePosition: typeof PIVOT_VALUE_POSITIONS[keyof typeof PIVOT_VALUE_POSITIONS]
  layout: PivotTableLayoutCode
  collapseInfo: PivotCollapseInfo
  options: PivotTableOptions
  valueFilter: Array<{ fieldId: string; filterInfo: PivotTableValueFilterRule }>
}

export interface PivotTableConfig {
  targetCellInfo: { unitId: string; subUnitId: string; sheetName?: string; row: number; col: number }
  sourceRangeInfo: PivotTableSourceInput
  pivotCacheId?: string
  fieldsConfig: PivotTableFieldsConfig
  isEmpty: boolean
}

export type PivotTableMatrixCell = Pick<SpreadsheetCell, 'row' | 'col' | 'value' | 'display' | 'style' | 'dataType'> & {
  v: SpreadsheetCell['value']
}

export interface PivotTableMatrix {
  getValue(row: number, col: number): PivotTableMatrixCell | undefined
  getMatrix(): Record<number, Record<number, PivotTableMatrixCell>>
}

interface PreviousMatrix {
  origin: Pick<PivotTableModel, 'source' | 'anchor' | 'outputRange'>
  values: ReturnType<PivotTableMatrix['getMatrix']>
}
const previousMatrices = new WeakMap<WorkbookModel, Map<string, PreviousMatrix>>()

const areas = Object.freeze({ filter: 'filterFields', row: 'rowFields', column: 'columnFields', value: 'valueFields', hidden: 'hiddenFields' } as const)
const areaOrder = ['filter', 'row', 'column', 'value', 'hidden'] as const
const sourceFieldTypes = { string: 1, number: 2, boolean: 3, date: 4, blank: 5, error: 6 } as const

export function normalizePivotTableArea(area: PivotTableFieldAreaInput): PivotFieldArea {
  if (area === 'column' || area === PivotTableFieldAreas.Column) return 'column'
  if (area === 'row' || area === PivotTableFieldAreas.Row) return 'row'
  if (area === 'value' || area === PivotTableFieldAreas.Value) return 'value'
  if (area === 'filter' || area === PivotTableFieldAreas.Filter) return 'filter'
  if (area === 'hidden' || area === PivotTableFieldAreas.Hidden) return 'hidden'
  throw new TypeError('Invalid pivot field area')
}

export function normalizePivotTableLayout(layout: PivotTableLayoutInput): keyof typeof PivotTableLayouts {
  if (layout === 'compact' || layout === PivotTableLayouts.compact) return 'compact'
  if (layout === 'outline' || layout === PivotTableLayouts.outline) return 'outline'
  if (layout === 'tabular' || layout === PivotTableLayouts.tabular) return 'tabular'
  throw new TypeError('Invalid pivot table layout')
}

export function pivotTableSourceInfo(report: PivotTableModel): PivotTableSourceInput {
  const { unitId, subUnitId, sheetName, range } = report.source
  const pivotCacheId = report.pivotCacheId ?? report.source.pivotCacheId
  return { unitId, subUnitId, sheetName,
    range: { startRow: range.startRow, startColumn: range.startCol, endRow: range.endRow, endColumn: range.endCol },
    ...(pivotCacheId ? { pivotCacheId } : {}) }
}

export function readPivotTableSourceFields(workbook: WorkbookModel, report: PivotTableModel) {
  const range = report.source.range
  const sheet = workbook.sheets.find(item => item.id === report.source.subUnitId)!
  const fields = getPivotSourceFields(workbook, report)
  const columns = new Map<number, { row: number; type: number }>()
  for (const cell of Object.values(sheet.cells)) {
    if (cell.row <= range.startRow || cell.row > range.endRow || cell.col < range.startCol || cell.col > range.endCol
      || (columns.get(cell.col)?.row ?? Infinity) <= cell.row) continue
    const value = sheetCellRecordValue(cell, workbook.date1904)
    if (value.type !== 'blank') columns.set(cell.col, { row: cell.row, type: sourceFieldTypes[value.type] })
  }
  return fields.map(field => ({ ...field, id: field.fieldId, name: field.fieldName,
    fieldDataType: columns.get(field.sourceColumn)?.type ?? sourceFieldTypes.blank }))
}

export function readPivotTableMatrix(workbook: WorkbookModel, report: PivotTableModel): PivotTableMatrix | undefined {
  const range = report.outputRange
  const sheet = workbook.sheets.find(item => item.id === report.anchor.subUnitId)
  if (!range || !sheet) return undefined
  const getValue = (row: number, col: number): PivotTableMatrixCell | undefined => {
    if (row < range.startRow || row > range.endRow || col < range.startCol || col > range.endCol) return undefined
    const cell = sheet.cells[`${row}:${col}`]
    if (!cell) return undefined
    return { row, col, value: cell.value, v: cell.value, display: cell.display, dataType: cell.dataType, style: cloneModel(cell.style) }
  }
  return {
    getValue,
    getMatrix() {
      const matrix: Record<number, Record<number, PivotTableMatrixCell>> = {}
      for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startCol; col <= range.endCol; col++) {
        const cell = getValue(row, col)
        if (cell) (matrix[row] ??= {})[col] = cell
      }
      return matrix
    },
  }
}

export function retainPreviousPivotMatrices(previous: WorkbookModel | undefined, next: WorkbookModel): void {
  if (!previous || previous === next || !next.pivotTables?.length || !previous.pivotTables?.length) return
  const snapshots = previousMatrices.get(previous), priorReports = new Map(previous.pivotTables.map(report => [report.id, report]))
  const retained = new Map<string, PreviousMatrix>()
  for (const report of next.pivotTables) {
    const prior = priorReports.get(report.id)
    if (!prior) continue
    if (prior.revision === report.revision && equivalentModelData(prior.anchor, report.anchor)
      && equivalentModelData(prior.outputRange, report.outputRange)) {
      const snapshot = snapshots?.get(report.id)
      if (snapshot) retained.set(report.id, snapshot)
      continue
    }
    const values = readPivotTableMatrix(previous, prior)?.getMatrix()
    if (values) retained.set(report.id, {
      origin: cloneModel({ source: prior.source, anchor: prior.anchor, outputRange: prior.outputRange }), values,
    })
  }
  if (retained.size) previousMatrices.set(next, retained)
}

export function readPreviousPivotMatrix(workbook: WorkbookModel, reportId: string, userId: string): PivotTableMatrix {
  const snapshot = previousMatrices.get(workbook)?.get(reportId)
  if (snapshot) {
    try {
      assertPivotReportReadPermission(workbook, snapshot.origin, userId)
      return {
        getValue(row, col) {
          const cell = snapshot.values[row]?.[col]
          return cell && cloneModel(cell)
        },
        getMatrix: () => cloneModel(snapshot.values),
      }
    } catch { /* The previous host or source can have different workbook permissions. */ }
  }
  return { getValue: () => undefined, getMatrix: () => ({}) }
}

export function pivotTableValueFilter(value?: PivotFieldFilter): PivotTableValueFilterRule | undefined {
  if (!value) return undefined
  return { type: 2, valueFieldId: value.valueFieldId, operator: value.operator,
    expected: value.expected2 === undefined ? value.expected : [value.expected, value.expected2] }
}

export function pivotFieldFilterFromRule(value: PivotFieldFilter | Omit<PivotTableValueFilterRule, 'type'>): PivotFieldFilter {
  const operator = normalizePivotNumericFilterOperator(value.operator)
  if ('expected2' in value) return normalizePivotValueFilter({ ...value, operator })
  const [expected, expected2] = Array.isArray(value.expected) ? value.expected : [value.expected]
  return normalizePivotValueFilter({ valueFieldId: value.valueFieldId, operator, expected, expected2 })
}

export function readPivotTableFieldSetting(field: PivotFieldModel, sourceFieldId: string): PivotTableDimensionSetting | PivotTableMeasureSetting {
  const common = { id: field.id, dataFieldId: sourceFieldId, sourceName: field.name,
    ...(field.displayName === undefined ? {} : { displayName: field.displayName }), ...(field.format === undefined ? {} : { format: field.format }) }
  if (field.area === 'value') return { ...common, subtotal: field.aggregation ?? 'sum', showDataAs: field.showDataAs && { ...field.showDataAs } }
  const dimension: PivotTableDimensionSetting = { ...common }
  if (field.sort) dimension.sortInfo = { type: field.sort }
  if (field.recordSelection) dimension.filterInfo = { type: 4, selection: cloneModel(field.recordSelection),
    groupedItems: field.groupedItems?.slice(), partialItems: field.partialItems?.slice(), selectedItems: field.selectedItems?.slice() }
  else if (field.groupedItems || field.selectedItems) dimension.filterInfo = { type: 3, list: [...(field.groupedItems ?? field.selectedItems ?? [])],
    partialItems: field.partialItems?.slice() }
  if (field.timelineDateRange) dimension.conditionFilter = { type: 4, dateRange: cloneModel(field.timelineDateRange), dateCondition: field.timelineDateCondition && cloneModel(field.timelineDateCondition) }
  else {
    const condition = field.dateFilter ?? field.labelFilter
    if (condition) dimension.conditionFilter = { type: 1, ...cloneModel(condition) }
    if (field.timelineDateCondition) dimension.timelineDateCondition = cloneModel(field.timelineDateCondition)
  }
  return dimension
}

export function readPivotTableFieldsConfig(workbook: WorkbookModel, report: PivotTableModel): PivotTableFieldsConfig {
  const values = getPivotValuesPosition(report)
  const sourceIds = new Map(getPivotSourceFields(workbook, report).map(field => [field.sourceColumn, field.fieldId]))
  const snapshot: PivotTableFieldsConfig = {
    dimension: Object.create(null), measure: Object.create(null), valueFields: [], filterFields: [], rowFields: [], columnFields: [],
    hiddenFields: [], valueIndex: values.index, valuePosition: PIVOT_VALUE_POSITIONS[values.position === 'row' ? 'Row' : values.position === 'column' ? 'Column' : 'None'],
    layout: PivotTableLayouts[report.options.layout ?? 'tabular'], collapseInfo: cloneModel(report.collapseInfo ?? {}),
    options: { ...report.options }, valueFilter: [],
  }
  for (const field of [...report.fields].sort((left, right) => left.position - right.position)) {
    const setting = readPivotTableFieldSetting(field, field.sourceFieldId ?? sourceIds.get(field.sourceColumn) ?? field.id)
    snapshot[areas[field.area]].push(field.id)
    if ('subtotal' in setting) snapshot.measure[field.id] = setting
    else snapshot.dimension[field.id] = setting
    const filterInfo = pivotTableValueFilter(field.valueFilter)
    if (filterInfo) snapshot.valueFilter.push({ fieldId: field.id, filterInfo })
  }
  return snapshot
}

export function preparePivotTableFieldsConfig(workbook: WorkbookModel, report: PivotTableModel, config: PivotTableFieldsConfig): PivotTableModel {
  const next = cloneModel(report)
  const sourceFields = new Map(getPivotSourceFields(workbook, report).map(field => [field.fieldId, field]))
  const previous = new Map(report.fields.map(field => [field.id, field]))
  const seen = new Set<string>()
  const valueFilters = new Map(config.valueFilter.map(({ fieldId, filterInfo }) => [fieldId, filterInfo]))
  if (valueFilters.size !== config.valueFilter.length) throw new Error('Duplicate pivot value filter')
  next.fields = areaOrder.flatMap((area) => {
    return config[areas[area]].map((id, position): PivotFieldModel => {
      const setting = (area === 'value' ? config.measure : config.dimension)[id]
      const source = setting && sourceFields.get(setting.dataFieldId)
      if (typeof id !== 'string' || !id.trim() || setting?.id !== id || !source || seen.has(id)) throw new Error(`Invalid pivot field configuration: ${id}`)
      if (setting.displayName !== undefined && typeof setting.displayName !== 'string' || setting.format !== undefined && typeof setting.format !== 'string') throw new TypeError('Invalid pivot field name or format')
      seen.add(id)
      const field: PivotFieldModel = { id, sourceFieldId: source.fieldId, sourceColumn: source.sourceColumn, name: source.fieldName, area, position }
      if (setting.displayName !== undefined) field.displayName = setting.displayName
      if (setting.format !== undefined) field.format = setting.format
      if ('subtotal' in setting) {
        if (area !== 'value' || !PIVOT_AGGREGATIONS.includes(setting.subtotal)) throw new TypeError('Invalid pivot measure')
        field.aggregation = setting.subtotal
        return field
      }
      if (area === 'value') throw new TypeError('Pivot measure requires an aggregation')
      if (setting.sortInfo) {
        if (!['ascending', 'descending'].includes(setting.sortInfo.type)) throw new TypeError('Invalid pivot dimension sort')
        field.sort = setting.sortInfo.type
      }
      const old = previous.get(id)
      if (old && old.sourceColumn === source.sourceColumn) {
        field.numberGroup = old.numberGroup && { ...old.numberGroup }
        field.dateGroupType = old.dateGroupType
        field.manualGroups = old.manualGroups && cloneModel(old.manualGroups)
      }
      applyDimensionFilters(field, setting)
      const valueFilter = valueFilters.get(id)
      if (valueFilter) {
        field.valueFilter = pivotFieldFilterFromRule(valueFilter)
        valueFilters.delete(id)
      }
      return field
    })
  })
  if (valueFilters.size || next.fields.some(field => field.valueFilter && !config.valueFields.includes(field.valueFilter.valueFieldId))) throw new Error('Pivot filter references an unconfigured field')
  next.collapseInfo = normalizePivotCollapseInfo(next, config.collapseInfo)
  if (!Object.keys(next.collapseInfo).length) delete next.collapseInfo
  if (!(config.options.allowMultipleFilters ?? next.options.allowMultipleFilters) && hasPivotMultipleFilters(next)) throw new Error('Pivot options disable multiple filters on the same source field')
  setPivotOptions(workbook, next, { ...config.options, layout: normalizePivotTableLayout(config.layout),
    valuePosition: normalizePivotValuePositionInput(config.valuePosition), valueIndex: config.valueIndex }, 'deferred')
  for (const id of config.valueFields) {
    const setting = config.measure[id]!
    if (setting.showDataAs) setPivotFieldSetting(workbook, next, id, { showDataAs: setting.showDataAs }, 'deferred')
  }
  next.revision = report.revision
  return next
}

export function configurePivotTableFields(workbook: WorkbookModel, report: PivotTableModel, config: PivotTableFieldsConfig): void {
  if (equivalentModelData(readPivotTableFieldsConfig(workbook, report), config)) return
  const next = preparePivotTableFieldsConfig(workbook, report, config)
  if (equivalentModelData(next, report)) return
  report.fields = next.fields
  report.options = next.options
  if (next.collapseInfo) report.collapseInfo = next.collapseInfo
  else delete report.collapseInfo
  refreshPivotTable(workbook, report)
}

function applyDimensionFilters(field: PivotFieldModel, setting: PivotTableDimensionSetting): void {
  const manual = setting.filterInfo
  if (manual?.type === 3 && !manual.isAll) {
    field.selectedItems = [...manual.list]
    field.groupedItems = [...manual.list]
    if (manual.partialItems?.length) field.partialItems = [...manual.partialItems]
  } else if (manual?.type === 4) {
    field.recordSelection = normalizePivotRecordSelection(manual.selection)
    field.selectedItems = manual.selectedItems?.slice()
    field.groupedItems = manual.groupedItems?.slice()
    field.partialItems = manual.partialItems?.slice()
  }
  const condition = setting.conditionFilter
  if (condition?.type === 1 && condition.operator.startsWith('date')) field.dateFilter = normalizePivotDateFilter({
    operator: condition.operator as PivotDateFilter['operator'], expected: (condition as PivotDateFilter).expected,
    useWholeDay: 'useWholeDay' in condition ? condition.useWholeDay : undefined,
  })
  else if (condition?.type === 1) field.labelFilter = normalizePivotLabelConditionFilter({
    operator: condition.operator as PivotLabelConditionFilter['operator'], expected: (condition as PivotLabelConditionFilter).expected,
  })
  else if (condition?.type === 4) {
    field.timelineDateRange = normalizeTimelineDateRange(condition.dateRange)
    if (condition.dateCondition) field.timelineDateCondition = normalizeTimelineDateCondition(condition.dateCondition)
  }
  if (setting.timelineDateCondition) field.timelineDateCondition = normalizeTimelineDateCondition(setting.timelineDateCondition)
}
