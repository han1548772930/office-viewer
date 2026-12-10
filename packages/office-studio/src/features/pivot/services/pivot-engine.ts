import {
  createCell,
  type CellRange,
  type CellScalar,
  type PivotAggregation,
  type PivotAxisOutputEntry,
  type PivotCollapseInfo,
  type PivotDateGroupType,
  type PivotDateGroupingMode,
  type PivotDateFilter,
  type PivotFieldArea,
  type PivotFieldFilter,
  type PivotFieldModel,
  type PivotLabelConditionFilter,
  type PivotManualGroup,
  type PivotNumberGroup,
  type PivotRecordSelection,
  type PivotShowDataAsInfo,
  type PivotTableModel,
  type PivotTableOptions,
  type PivotTableSource,
  type PivotValuePosition,
  type SpreadsheetCell,
  type SpreadsheetSheet,
  type WorkbookModel,
} from '../../../domain/model'
import { randomId } from '../../../api/model-utils'
import { aggregatePivotValues } from './pivot-aggregate.ts'
import { pivotRenderingDeferred } from './pivot-calculation-runtime.ts'
import { consumePivotCalculation, consumePivotCalculationAsync, PIVOT_PLAN_CHUNK, sortPivotCalculationItems,
  type PivotCalculationScheduler, type PivotCalculationSteps } from './pivot-calculation-scheduler.ts'
import { equivalentModelData } from '../../../platform/commands/model-equivalence.ts'
import { isRecordValue, pivotRecordScalar, pivotRecordValueKey, type PivotRecordValue, type RecordValue } from '../../../domain/record-value.ts'
import { sheetCellRecordValue } from '../../sheet-workbench/sheet-record-value.ts'
import { parseTimelineDate } from '../../slicer/timeline-date'
import type { ITimelineDateCondition, ITimelineRange } from '../../../domain/timeline-filters.ts'
import { compileTimelineSerialCondition, compileTimelineSerialRange, normalizeTimelineDateCondition, normalizeTimelineDateRange,
  timelineDateConditionToPivot } from '../../slicer/timeline-date-filter.ts'
import { classifySheetNumberFormat, formatSheetValue } from '../../sheet-workbench/sheet-number-format'
import { resolveSheetCellStyle } from '../../sheet-workbench/sheet-style-inheritance.ts'
import { applyPivotShowDataAs, normalizePivotShowDataAs, PIVOT_SHOW_DATA_AS_BLANK_ITEM, pivotShowDataAsItemKey, pivotShowDataAsNumberFormat,
  resolvePivotShowDataAsBaseField, type PivotShowDataAsBaseItemOption, type PivotShowDataAsScope } from './pivot-show-data-as.ts'
import { assertPivotCollapseGroupingChange, equalPivotCollapseInfo, getPivotAxisState as pivotAxisState,
  normalizePivotCollapseInfo, pivotAxisField, pivotCategoryStepField, preparePivotCategoryLevel, preparePivotCollapse,
  projectPivotAxisSteps, retainPivotCollapseInfo, type PivotAxisArea, type PivotAxisState } from './pivot-axis-state.ts'
export { getPivotCollapse } from './pivot-axis-state.ts'
import { clearPivotFieldFilterState, clearPivotReportFilterState, compilePivotDateFilter, compilePivotLabelConditionFilter,
  compilePivotRecordSelection, getPivotFieldFilterCategories, hasPivotMultipleFilters, normalizePivotDateFilter,
  normalizePivotLabelConditionFilter, normalizePivotRecordSelection, normalizePivotValueFilter, pivotFilterSourceKey,
  replacePivotFilterCategory, testPivotNumericFilter } from './pivot-filter-predicate.ts'
export { getPivotFieldFilterCategories, hasPivotMultipleFilters } from './pivot-filter-predicate.ts'
import { adjustPivotValuesIndexForFieldEdit, expandPivotValuesAxisSteps, normalizePivotValuesPosition,
  retainPivotValuesIndexAfterRemoval } from './pivot-values-position.ts'
import { assertPivotTableLayoutOptions } from './pivot-table-layout-options.ts'
import { preparePivotTableCellPresentation } from './pivot-table-cell-style.ts'
import { pivotTableCellCollapseTarget, pivotTableFilterCells, pivotTableReportLayout } from './pivot-table-report-layout.ts'
export { getPivotValuesPosition } from './pivot-values-position.ts'

export interface PivotSourceFieldInfo {
  fieldId: string
  fieldName: string
  sourceColumn: number
}

export interface PivotDrillDownEntry {
  fieldFilters: Record<string, CellScalar>
  fieldMembers?: Record<string, CellScalar[]>
  valueFieldId: string
}

export interface PivotTableModelWithDrillDown extends PivotTableModel {
  drillDownMap?: Record<string, PivotDrillDownEntry>
}

export interface PivotTableSourceInput {
  unitId: string
  subUnitId: string
  sheetName: string
  pivotCacheId?: string
  range: { startRow: number; startColumn: number; endRow: number; endColumn: number }
}

export interface PivotTableAnchorInput {
  unitId: string
  subUnitId: string
  row: number
  col: number
}

export interface PivotRenderResult {
  outputRange?: CellRange
  generatedCellKeys: string[]
  drillDownMap: Record<string, PivotDrillDownEntry>
}

export interface PivotCalculationResult {
  values: CellScalar[][]
  headerRows: number
  drillDownMap: Record<string, PivotDrillDownEntry>
  numberFormats: Record<string, string>
  indentLevels: Record<string, number>
  rowAxis: PivotAxisOutputEntry[]
  columnAxis: PivotAxisOutputEntry[]
}

export type PivotRenderMode = 'worksheet' | 'data-only'
/** Deferred is for detached field batches only; their caller performs one final refresh. */
export type PivotRefreshMode = PivotRenderMode | 'deferred'

export class PivotOutputConflictError extends Error {
  constructor(message: string) { super(message); this.name = 'PivotOutputConflictError' }
}

export const PIVOT_AGGREGATIONS: readonly PivotAggregation[] = ['average', 'count', 'countNums', 'max', 'min', 'product', 'stdDev', 'stdDevp', 'sum', 'var', 'varp']

export interface SourceRecord {
  row: number
  values: CellScalar[]
}

interface Group {
  values: CellScalar[]
  key: string
  memberValues: Record<string, CellScalar[]>
}

export type PivotDateGroup = PivotDateGroupType
export type PivotDateMode = PivotDateGroupingMode
export type PivotNumberGroupSettings = PivotNumberGroup
export type PivotManualGroupSettings = PivotManualGroup

interface OutputRow {
  group: Group | null
  valueFieldId?: string
  total: boolean
  subtotalLevel?: number
  collapsedLevel?: number
  parentHeaderLevel?: number
}

interface OutputColumn {
  group: Group | null
  valueFieldId?: string
  total: boolean
  subtotalLevel?: number
  collapsedLevel?: number
}

const defaultOptions = (): PivotTableOptions => ({
  repeatRowLabels: false,
  showRowGrandTotal: true,
  showColGrandTotal: true,
  showRowSubtotals: true,
  showColSubtotals: true,
  valuePosition: 'column',
})

export function normalizePivotSource(input: PivotTableSourceInput, workbook: WorkbookModel): PivotTableSource {
  const sheet = workbook.sheets.find((candidate) => candidate.id === input.subUnitId)
  if (!sheet || workbook.id !== input.unitId) throw new Error('Pivot source worksheet does not belong to the workbook')
  const range = {
    startRow: input.range.startRow,
    startCol: input.range.startColumn,
    endRow: input.range.endRow,
    endCol: input.range.endColumn,
  }
  validateRange(range)
  if (range.endRow <= range.startRow) throw new RangeError('Pivot source must contain a header and at least one data row')
  if (range.endCol < range.startCol) throw new RangeError('Pivot source must contain at least one column')
  if (range.endRow >= (sheet.rowCount ?? 1_048_576) || range.endCol >= (sheet.columnCount ?? 16_384)) throw new RangeError('Pivot source exceeds worksheet dimensions')
  if (input.pivotCacheId !== undefined && (typeof input.pivotCacheId !== 'string' || !input.pivotCacheId.trim())) throw new TypeError('Invalid pivot cache ID')
  return { unitId: input.unitId, subUnitId: input.subUnitId, sheetName: sheet.name, range,
    ...(input.pivotCacheId ? { pivotCacheId: input.pivotCacheId } : {}) }
}

/** A real report model without registration, output reservation, cells or derived output metadata. */
export function createDetachedPivotReport(workbook: WorkbookModel, sourceInput: PivotTableSourceInput,
  anchorInput: PivotTableAnchorInput, id = randomId('pivot')): PivotTableModel {
  const source = normalizePivotSource(sourceInput, workbook)
  const host = workbook.sheets.find(sheet => sheet.id === anchorInput.subUnitId)
  if (!host || anchorInput.unitId !== workbook.id) throw new Error('Pivot anchor worksheet does not belong to the workbook')
  validateIndex(anchorInput.row, 'anchor row'); validateIndex(anchorInput.col, 'anchor column')
  if (anchorInput.row >= 1_048_576 || anchorInput.col >= 16_384) throw new RangeError('Pivot anchor exceeds worksheet bounds')
  if (typeof id !== 'string' || !id.trim()) throw new TypeError('Invalid pivot report ID')
  return { id, source, ...(source.pivotCacheId ? { pivotCacheId: source.pivotCacheId } : {}),
    anchor: { ...anchorInput }, fields: [], options: defaultOptions(), revision: 0 }
}

export function createPivotTable(
  workbook: WorkbookModel,
  sourceInput: PivotTableSourceInput,
  anchorInput: PivotTableAnchorInput,
  id = randomId('pivot')
): PivotTableModelWithDrillDown {
  const detached = createDetachedPivotReport(workbook, sourceInput, anchorInput, id)
  const anchorSheet = workbook.sheets.find((sheet) => sheet.id === anchorInput.subUnitId)
  if (!anchorSheet) throw new Error('Pivot anchor worksheet does not belong to the workbook')
  const model: PivotTableModelWithDrillDown = {
    ...detached,
    generatedCellKeys: [],
    drillDownMap: {},
  }
  // Reserve the requested anchor as part of creation. Without this preflight,
  // a pivot with no value field has no output range yet and a later field
  // mutation could fail after leaving a partially configured pivot in history.
  ensureNoOutputConflict(
    workbook,
    model,
    { startRow: anchorInput.row, startCol: anchorInput.col, endRow: anchorInput.row, endCol: anchorInput.col },
    anchorSheet,
  )
  workbook.pivotTables ??= []
  workbook.pivotTables.push(model)
  renderPivotTable(workbook, model)
  return model
}

export function getPivotSourceFields(workbook: WorkbookModel, pivot: PivotTableModel): PivotSourceFieldInfo[] {
  const source = sourceSheet(workbook, pivot)
  const retained = workbook.pivotCaches?.find(cache => cache.id === (pivot.pivotCacheId ?? pivot.source.pivotCacheId))?.fields
  const result: PivotSourceFieldInfo[] = []
  for (let column = pivot.source.range.startCol; column <= pivot.source.range.endCol; column++) {
    const header = cellValue(source, pivot.source.range.startRow, column)
    const declared = pivot.fields.find(field => field.sourceColumn === column)?.sourceFieldId
    const fieldId = declared ?? retained?.find(field => field.sourceColumn === column)?.id ?? String(column - pivot.source.range.startCol)
    result.push({ fieldId, fieldName: header == null || header === '' ? `Column ${column - pivot.source.range.startCol + 1}` : String(header), sourceColumn: column })
  }
  return result
}

/** Rebind each report instance to the matching source header, preserving duplicate measures and IDs. */
export function updatePivotSourceRange(workbook: WorkbookModel, pivot: PivotTableModel, input: PivotTableSourceInput): void {
  const next = createDetachedPivotReport(workbook, input, pivot.anchor, pivot.id)
  const oldSource = pivot.source, range = next.source.range
  if (oldSource.subUnitId === next.source.subUnitId && oldSource.range.startRow === range.startRow
    && oldSource.range.endRow === range.endRow && oldSource.range.startCol === range.startCol
    && oldSource.range.endCol === range.endCol && (next.pivotCacheId === undefined || next.pivotCacheId === pivot.pivotCacheId)) return

  const previous = pivot.fields
  if (next.pivotCacheId === (pivot.pivotCacheId ?? oldSource.pivotCacheId)) {
    delete next.pivotCacheId
    delete next.source.pivotCacheId
  }
  const cache = workbook.pivotCaches?.find(item => item.id === next.pivotCacheId)
  if (cache && (cache.source.subUnitId !== next.source.subUnitId
    || cache.source.range.startRow !== range.startRow || cache.source.range.endRow !== range.endRow
    || cache.source.range.startCol !== range.startCol || cache.source.range.endCol !== range.endCol)) {
    throw new Error('Pivot cache belongs to another source range')
  }
  ensureNoOutputConflict(workbook, next, pivot.outputRange ?? anchorRange(pivot.anchor), targetSheet(workbook, pivot), pivot.generatedCellKeys)
  const oldFields = getPivotSourceFields(workbook, pivot), newFields = getPivotSourceFields(workbook, next)
  const matches = new Map<number, PivotSourceFieldInfo>(), available = new Map<number, PivotSourceFieldInfo>()
  for (const field of newFields) available.set(field.sourceColumn, field)
  if (oldSource.subUnitId === next.source.subUnitId) {
    for (const field of oldFields) {
      const match = available.get(field.sourceColumn)
      if (match?.fieldName !== field.fieldName) continue
      matches.set(field.sourceColumn, match)
      available.delete(match.sourceColumn)
    }
  }
  const byName = new Map<string, PivotSourceFieldInfo[]>()
  for (const field of available.values()) {
    const group = byName.get(field.fieldName) ?? []
    group.push(field)
    byName.set(field.fieldName, group)
  }
  for (const old of oldFields) {
    if (matches.has(old.sourceColumn)) continue
    const match = byName.get(old.fieldName)?.shift()
    if (match) matches.set(old.sourceColumn, match)
  }
  pivot.source = next.source
  if (next.pivotCacheId) pivot.pivotCacheId = next.pivotCacheId
  else delete pivot.pivotCacheId
  pivot.fields = previous.flatMap(field => {
    const match = matches.get(field.sourceColumn)
    return match ? [{ ...field, sourceColumn: match.sourceColumn, sourceFieldId: match.fieldId, name: match.fieldName }] : []
  })
  const retained = new Set(pivot.fields.map(field => field.id))
  for (const field of pivot.fields) {
    if (field.valueFilter && !retained.has(field.valueFilter.valueFieldId)) delete field.valueFilter
    if (field.showDataAs?.baseFieldId && !retained.has(field.showDataAs.baseFieldId)) delete field.showDataAs
  }
  reindexFields(pivot)
  retainPivotValuesIndexAfterRemoval(pivot, previous)
  publishPivotCollapseInfo(pivot, retainPivotCollapseInfo(pivot, pivot.collapseInfo))
  refreshPivotTable(workbook, pivot)
}

export function movePivotTable(workbook: WorkbookModel, pivot: PivotTableModel, anchor: PivotTableAnchorInput): void {
  if (anchor.unitId !== workbook.id) throw new Error('Pivot target worksheet does not belong to the workbook')
  validateIndex(anchor.row, 'anchor row')
  validateIndex(anchor.col, 'anchor column')
  if (anchor.row >= 1_048_576 || anchor.col >= 16_384) throw new RangeError('Pivot anchor exceeds worksheet bounds')
  if (pivot.anchor.subUnitId === anchor.subUnitId && pivot.anchor.row === anchor.row && pivot.anchor.col === anchor.col) return
  const oldTarget = targetSheet(workbook, pivot)
  const sameSheet = pivot.anchor.subUnitId === anchor.subUnitId
  const next = { ...pivot, anchor }
  ensureNoOutputConflict(workbook, next, anchorRange(anchor), targetSheet(workbook, next), sameSheet ? pivot.generatedCellKeys : [])
  if (!sameSheet) {
    removeGeneratedCells(oldTarget, pivot)
    pivot.generatedCellKeys = []
  }
  pivot.anchor = { ...anchor }
  refreshPivotTable(workbook, pivot)
}

function anchorRange(anchor: PivotTableAnchorInput): CellRange {
  return { startRow: anchor.row, endRow: anchor.row, startCol: anchor.col, endCol: anchor.col }
}

/** Source-order distinct raw values; grouping and report filters do not change this list. */
export function getPivotSourceFieldItems(workbook: WorkbookModel, pivot: PivotTableModel, sourceFieldId: string): CellScalar[] {
  const info = resolveField(workbook, pivot, sourceFieldId), sheet = sourceSheet(workbook, pivot)
  const items = new Set<CellScalar>()
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) items.add(cellValue(sheet, row, info.sourceColumn))
  return [...items]
}

export function setPivotField(
  workbook: WorkbookModel,
  pivot: PivotTableModel,
  fieldIdOrIndex: string | number,
  area: PivotFieldArea,
  position?: number,
  mode: PivotRefreshMode = 'worksheet',
  instanceId?: string | null,
): void {
  if (!['row', 'column', 'filter', 'value', 'hidden'].includes(area)) throw new TypeError('Invalid pivot field area')
  if (instanceId !== undefined && instanceId !== null && (typeof instanceId !== 'string' || !instanceId.trim())) {
    throw new TypeError('Pivot field instance ID must be a nonempty string')
  }
  const info = resolveField(workbook, pivot, fieldIdOrIndex)
  const matchingSource = (field: PivotFieldModel) => field.sourceFieldId === info.fieldId || field.sourceColumn === info.sourceColumn
  const existing = typeof instanceId === 'string' ? requirePivotField(pivot, instanceId)
    : pivot.fields.find(field => matchingSource(field) && (instanceId !== null || area !== 'value' && field.area === area))
  if (existing && existing.sourceColumn !== info.sourceColumn) throw new Error('Pivot field instance belongs to another source column')
  if (existing?.area === 'value' && area !== 'value' && pivot.fields.some(field => field.valueFilter?.valueFieldId === existing.id)) {
    throw new Error('A value field used by a surviving value filter cannot leave the value area')
  }
  if (existing && area !== 'row' && area !== 'column' && pivot.fields.some(field => field !== existing && field.showDataAs?.baseFieldId === existing.id)) {
    throw new Error('A base field used by a surviving Show Values As rule must remain on a row or column axis')
  }
  const siblings = areaFields(pivot, area, existing?.id)
  const nextPosition = normalizePosition(position, siblings.length)
  const previousOrder = pivot.fields.map(field => ({ id: field.id, area: field.area, position: field.position }))
  let editedId: string
  if (existing) {
    if (existing.area === area && existing.position === nextPosition) return
    editedId = existing.id
    existing.area = area
    if (area === 'value') {
      existing.aggregation ??= 'sum'
      delete existing.selectedItems; delete existing.groupedItems; delete existing.partialItems; delete existing.recordSelection
      delete existing.labelFilter; delete existing.dateFilter; delete existing.timelineDateRange; delete existing.timelineDateCondition; delete existing.valueFilter; delete existing.sort
      delete existing.numberGroup; delete existing.dateGroupType; delete existing.manualGroups
    } else { delete existing.aggregation; delete existing.showDataAs }
    siblings.splice(nextPosition, 0, existing)
  } else {
    let localId = info.fieldId
    while (pivot.fields.some(field => field.id === localId)) localId = randomId('pivot-field')
    const field: PivotFieldModel = {
      id: localId,
      sourceFieldId: info.fieldId,
      sourceColumn: info.sourceColumn,
      name: info.fieldName,
      area,
      position: nextPosition,
      ...(area === 'value' ? { aggregation: 'sum' as const } : {}),
    }
    pivot.fields.push(field)
    editedId = field.id
    siblings.splice(nextPosition, 0, field)
  }
  siblings.forEach((field, index) => { field.position = index })
  reindexFields(pivot)
  adjustPivotValuesIndexForFieldEdit(pivot, previousOrder, editedId)
  publishPivotCollapseInfo(pivot, retainPivotCollapseInfo(pivot, pivot.collapseInfo))
  refreshPivotTable(workbook, pivot, mode)
}

export function removePivotFields(workbook: WorkbookModel, pivot: PivotTableModel, fieldIds: string | string[], mode: PivotRefreshMode = 'worksheet'): void {
  const ids = new Set(Array.isArray(fieldIds) ? fieldIds.map(String) : [String(fieldIds)])
  if (!pivot.fields.some(field => ids.has(field.id))) return
  if (pivot.fields.some(field => !ids.has(field.id) && field.valueFilter && ids.has(field.valueFilter.valueFieldId))) {
    throw new Error('A value field used by a surviving value filter cannot be removed')
  }
  if (pivot.fields.some(field => !ids.has(field.id) && field.showDataAs && ids.has(field.showDataAs.baseFieldId))) {
    throw new Error('A base field used by a surviving Show Values As rule cannot be removed')
  }
  const previousOrder = pivot.fields.map(field => ({ id: field.id, area: field.area, position: field.position }))
  pivot.fields = pivot.fields.filter((field) => !ids.has(field.id))
  reindexFields(pivot)
  retainPivotValuesIndexAfterRemoval(pivot, previousOrder)
  publishPivotCollapseInfo(pivot, retainPivotCollapseInfo(pivot, pivot.collapseInfo))
  refreshPivotTable(workbook, pivot, mode)
}

export function movePivotField(workbook: WorkbookModel, pivot: PivotTableModel, instanceId: string, area: PivotFieldArea, index: number): void {
  const field = requirePivotField(pivot, instanceId)
  setPivotField(workbook, pivot, field.sourceFieldId ?? field.sourceColumn - pivot.source.range.startCol, area, index, 'worksheet', instanceId)
}

export function resetPivotFields(workbook: WorkbookModel, pivot: PivotTableModel, area?: PivotFieldArea, mode: PivotRefreshMode = 'worksheet'): void {
  const removed = new Set(pivot.fields.filter(field => area === undefined || field.area === area).map(field => field.id))
  for (const field of pivot.fields) {
    if (field.valueFilter && removed.has(field.valueFilter.valueFieldId)) delete field.valueFilter
    if (field.showDataAs?.baseFieldId && removed.has(field.showDataAs.baseFieldId)) delete field.showDataAs
  }
  removePivotFields(workbook, pivot, [...removed], mode)
}

export function setPivotOptions(workbook: WorkbookModel, pivot: PivotTableModel, options: Partial<PivotTableOptions>, mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotTableLayoutOptions(options)
  if (options.valuePosition !== undefined || options.valueIndex !== undefined) {
    normalizePivotValuesPosition(options.valuePosition === undefined ? pivot.options.valuePosition : options.valuePosition,
      options.valueIndex === undefined ? pivot.options.valueIndex === undefined ? -1 : pivot.options.valueIndex : options.valueIndex)
  }
  for (const key of ['repeatRowLabels', 'showRowGrandTotal', 'showColGrandTotal', 'showRowSubtotals', 'showColSubtotals', 'allowMultipleFilters'] as const) {
    if (options[key] !== undefined && typeof options[key] !== 'boolean') throw new TypeError(`Invalid pivot option: ${key}`)
  }
  if (options.layout !== undefined && !['compact', 'outline', 'tabular'].includes(options.layout)) throw new TypeError('Invalid pivot table layout')
  const next = { ...pivot.options }
  for (const key of ['repeatRowLabels', 'repeatColLabels', 'rowSubtotalPosition', 'pageWrap', 'pageOverThenDown', 'showRowGrandTotal', 'showColGrandTotal', 'showRowSubtotals', 'showColSubtotals', 'valuePosition', 'valueIndex', 'allowMultipleFilters', 'layout'] as const) {
    if (key === 'allowMultipleFilters' && options[key] === false && next[key] === undefined) continue
    if (key === 'valueIndex' && options[key] === -1) { delete next.valueIndex; continue }
    if (options[key] !== undefined) Object.assign(next, { [key]: options[key] })
  }
  const cleared = options.allowMultipleFilters === false && hasPivotMultipleFilters(pivot) && clearPivotReportFilterState(pivot)
  if (JSON.stringify(next) === JSON.stringify(pivot.options) && !cleared) return
  pivot.options = next
  refreshPivotTable(workbook, pivot, mode)
}

export function setPivotValuesPosition(workbook: WorkbookModel, pivot: PivotTableModel, position: PivotValuePosition,
  index = -1, mode: PivotRefreshMode = 'worksheet'): void {
  const state = normalizePivotValuesPosition(position, index)
  setPivotOptions(workbook, pivot, { valuePosition: state.position, valueIndex: state.index }, mode)
}

export function setPivotFieldSetting(
  workbook: WorkbookModel,
  pivot: PivotTableModel,
  fieldId: string,
  setting: { displayName?: string; format?: string; subtotalType?: PivotAggregation; showDataAs?: PivotShowDataAsInfo | null },
  mode: PivotRefreshMode = 'worksheet',
): void {
  const field = requirePivotField(pivot, fieldId)
  if (setting.subtotalType !== undefined && !PIVOT_AGGREGATIONS.includes(setting.subtotalType)) throw new TypeError('Invalid pivot aggregation')
  if (setting.subtotalType !== undefined && field.area !== 'value') throw new Error('Aggregation settings require a value field')
  const hasShowDataAs = Object.hasOwn(setting, 'showDataAs')
  if (hasShowDataAs && field.area !== 'value') throw new Error('Show Values As requires a value field')
  const showDataAs = hasShowDataAs
    ? normalizePivotShowDataAs(pivot, setting.showDataAs ?? null, base => showDataAsBaseItems(workbook, pivot, base)) : undefined
  const before = JSON.stringify(field)
  if (setting.displayName !== undefined) field.displayName = setting.displayName
  if (setting.format !== undefined) field.format = setting.format
  if (setting.subtotalType !== undefined) field.aggregation = setting.subtotalType
  if (hasShowDataAs) {
    if (!showDataAs) delete field.showDataAs
    else if (!field.showDataAs || field.showDataAs.type !== showDataAs.type || field.showDataAs.baseFieldId !== showDataAs.baseFieldId
      || field.showDataAs.baseItem !== showDataAs.baseItem || field.showDataAs.baseItemType !== showDataAs.baseItemType
      || !Object.is(field.showDataAs.baseItemValue, showDataAs.baseItemValue)) field.showDataAs = showDataAs
  }
  if (JSON.stringify(field) !== before) refreshPivotTable(workbook, pivot, mode)
}

export function setPivotShowDataAs(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string,
  showDataAs: PivotShowDataAsInfo | null, mode: PivotRefreshMode = 'worksheet'): void {
  if (showDataAs === undefined) throw new TypeError('Show Values As requires a rule or an explicit reset')
  setPivotFieldSetting(workbook, pivot, fieldId, { showDataAs }, mode)
}

export function getPivotShowDataAs(pivot: PivotTableModel, fieldId: string): PivotShowDataAsInfo | undefined {
  const field = requirePivotField(pivot, fieldId)
  return field.area === 'value' && field.showDataAs ? { ...field.showDataAs } : undefined
}

/** Report checklist keys share the exact grouping used by aggregation; filters do not hide picker members. */
export function getPivotGroupedFieldItems(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): string[] {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Value fields cannot provide label filter items')
  return [...new Set(showDataAsBaseItems(workbook, pivot, field).map(value => String(value ?? '')))]
}

/** Grouped, real source members for the Show Values As base-item picker. */
export function getPivotShowDataAsBaseItems(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): string[] {
  const field = resolvePivotShowDataAsBaseField(pivot, fieldId)
  return [...new Set(showDataAsBaseItems(workbook, pivot, field).map(pivotShowDataAsItemKey))]
}

/** Uses the canonical base key even when the display label uses number or date formatting. */
export function getPivotShowDataAsBaseItemOptions(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): PivotShowDataAsBaseItemOption[] {
  const field = resolvePivotShowDataAsBaseField(pivot, fieldId), sheet = sourceSheet(workbook, pivot)
  const items = new Map<string, string>()
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    const cell = sheet.cells[`${row}:${field.sourceColumn}`]
    const item = groupedLabel(field, cell?.value ?? null, workbook.date1904), key = pivotShowDataAsItemKey(item)
    const label = key === PIVOT_SHOW_DATA_AS_BLANK_ITEM ? '（空白）' : typeof item === 'number'
      ? formatSheetValue(item, cell?.style.numberFormat ?? 'General', workbook.date1904) ?? key : key
    const previous = items.get(key)
    items.set(key, previous === undefined || previous === label ? label : key)
  }
  return [...items].map(([value, label]) => ({ value, label }))
}

export function getPivotCollapseItems(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): string[] {
  const field = pivotAxisField(pivot, fieldId, true)
  return [...new Set(showDataAsBaseItems(workbook, pivot, field).map(value => String(value ?? '')))]
}

export function getPivotAxisState(workbook: WorkbookModel, pivot: PivotTableModel, area: PivotAxisArea = 'row'): PivotAxisState {
  getPivotSourceFields(workbook, pivot)
  return pivotAxisState(pivot, area)
}

export function setPivotCollapse(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, collapse: boolean,
  item?: string, mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const field = pivotAxisField(pivot, fieldId, true)
  const next = preparePivotCollapse(pivot, field.id, collapse, item, item === undefined ? [] : showDataAsBaseItems(workbook, pivot, field))
  if (publishPivotCollapseInfo(pivot, next, true)) refreshPivotTable(workbook, pivot, mode)
}

export function setPivotCellCollapse(workbook: WorkbookModel, pivot: PivotTableModel, row: number, col: number, collapse: boolean): void {
  validateIndex(row, 'pivot worksheet row')
  validateIndex(col, 'pivot worksheet column')
  if (typeof collapse !== 'boolean') throw new TypeError('Pivot collapse state must be boolean')
  if (!pivot.outputRange || !contains(pivot.outputRange, row, col)) throw new RangeError('Cell is outside the pivot report')
  const retained = pivot.axisOutput
  const axes = retained && (retained.rowAxis.length || retained.columnAxis.length) ? retained : calculatePivotReport(workbook, pivot)
  const target = pivotTableCellCollapseTarget(pivot, row, col, axes)
  if (!target) throw new RangeError('Cell does not contain a collapsible pivot member')
  setPivotCollapse(workbook, pivot, target.field.id, collapse, String(target.item.fieldFilters[target.field.id] ?? ''))
}

/** Full configuration can atomically reset or remap the hierarchy alongside new fields/grouping. */
export function setPivotCollapseInfo(workbook: WorkbookModel, pivot: PivotTableModel, info: PivotCollapseInfo | null,
  mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const next = normalizePivotCollapseInfo(pivot, info === null ? {} : info, field => showDataAsBaseItems(workbook, pivot, field))
  if (publishPivotCollapseInfo(pivot, next, true)) refreshPivotTable(workbook, pivot, mode)
}

export function setPivotCategoryLevel(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string,
  mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const next = preparePivotCategoryLevel(pivot, fieldId)
  if (publishPivotCollapseInfo(pivot, next, true)) refreshPivotTable(workbook, pivot, mode)
}

export function stepPivotCategoryLevel(workbook: WorkbookModel, pivot: PivotTableModel, direction: 'expand' | 'collapse',
  mode: PivotRefreshMode = 'worksheet'): boolean {
  assertPivotHierarchyRefreshMode(mode)
  normalizePivotCollapseInfo(pivot, pivot.collapseInfo ?? {})
  const fieldId = pivotCategoryStepField(pivot, direction)
  if (!fieldId) return false
  setPivotCollapse(workbook, pivot, fieldId, direction === 'collapse', undefined, mode)
  return true
}

function publishPivotCollapseInfo(pivot: PivotTableModel, next: PivotCollapseInfo, normalizeCurrent = false): boolean {
  const current = normalizeCurrent ? normalizePivotCollapseInfo(pivot, pivot.collapseInfo ?? {}) : pivot.collapseInfo
  if (equalPivotCollapseInfo(current, next)) return false
  if (Object.keys(next).length) pivot.collapseInfo = next
  else delete pivot.collapseInfo
  return true
}

function assertPivotHierarchyRefreshMode(mode: PivotRefreshMode): void {
  if (!['worksheet', 'data-only', 'deferred'].includes(mode)) throw new TypeError('Invalid pivot refresh mode')
}

export function setPivotSort(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, direction: 'ascending' | 'descending' | null, mode: PivotRefreshMode = 'worksheet'): void {
  const field = requirePivotField(pivot, fieldId)
  if (field.area !== 'row' && field.area !== 'column') throw new Error('Only row and column fields can be label-sorted')
  if (direction !== null && !['ascending', 'descending'].includes(direction)) throw new TypeError('Invalid pivot sort direction')
  const next = direction ?? undefined
  if (field.sort === next) return
  field.sort = next
  refreshPivotTable(workbook, pivot, mode)
}

export interface PivotManualFilterOptions {
  /** Existing callers use source strings; fixed checklist commands opt into grouped keys. */
  keyMode?: 'source' | 'grouped'
  partialItems?: string[]
}

function pivotMemberPredicate(field: PivotFieldModel, date1904: boolean): (value: PivotRecordValue, typedValue?: RecordValue) => boolean {
  const selected = field.selectedItems === undefined ? undefined : new Set(field.selectedItems)
  const records = field.recordSelection ? compilePivotRecordSelection(field.recordSelection) : undefined
  if (field.groupedItems === undefined) return records ?? (value => selected === undefined || selected.has(String(pivotRecordScalar(value) ?? '')))
  const grouped = new Set(field.groupedItems), partial = new Set(field.partialItems ?? [])
  return (value, typedValue) => {
    const key = String(groupedLabel(field, pivotRecordScalar(value), date1904) ?? '')
    return grouped.has(key) || partial.has(key) && (records?.(value, typedValue) ?? false)
  }
}

export function getPivotManualFilterItemState(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): { checkedItems: string[]; partialItems: string[] } {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Value fields cannot provide manual filter items')
  const matches = pivotMemberPredicate(field, workbook.date1904), source = sourceSheet(workbook, pivot)
  const groups = new Map<string, { selected: boolean; unselected: boolean }>()
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    const value = cellValue(source, row, field.sourceColumn), key = String(groupedLabel(field, value, workbook.date1904) ?? '')
    const group = groups.get(key) ?? { selected: false, unselected: false }
    if (matches(value, sheetCellRecordValue(source.cells[`${row}:${field.sourceColumn}`], workbook.date1904))) group.selected = true; else group.unselected = true
    groups.set(key, group)
  }
  return { checkedItems: [...groups].filter(([, state]) => state.selected && !state.unselected).map(([key]) => key),
    partialItems: [...groups].filter(([, state]) => state.selected && state.unselected).map(([key]) => key) }
}

/** Raw scalar identity, independent of report-local field IDs and displayed grouping keys. */
export function getPivotSourceRecordSelection(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): PivotRecordSelection | undefined {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Value fields cannot provide source member selections')
  const sourceId = pivotFilterSourceKey(pivot, field)
  const fields = pivot.fields.filter(candidate => candidate.area !== 'value' && pivotFilterSourceKey(pivot, candidate) === sourceId
    && getPivotFieldFilterCategories(candidate).has('member'))
  if (!fields.length) return undefined
  const direct = fields.length === 1 ? fields[0] : undefined
  if (direct && direct.groupedItems === undefined && direct.recordSelection) return normalizePivotRecordSelection(direct.recordSelection)
  const predicates = fields.map(candidate => pivotMemberPredicate(candidate, workbook.date1904))
  const matches = (value: PivotRecordValue, typedValue?: RecordValue) => predicates.every(predicate => predicate(value, typedValue))
  const source = sourceSheet(workbook, pivot), mode = direct?.recordSelection?.mode === 'exclude' ? 'exclude' : 'include'
  const typedAuthority = fields.some(candidate => candidate.recordSelection?.mode !== 'all' && candidate.recordSelection?.values.some(isRecordValue))
  const values: PivotRecordValue[] = []
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    const value = cellValue(source, row, field.sourceColumn)
    const typedValue = sheetCellRecordValue(source.cells[`${row}:${field.sourceColumn}`], workbook.date1904)
    if (matches(value, typedValue) === (mode === 'include')) values.push(typedAuthority ? typedValue : value)
  }
  // A source prune never discards explicitly retained raw include/exclude identities.
  if (direct?.recordSelection && direct.recordSelection.mode !== 'all') {
    for (const value of direct.recordSelection.values) if (matches(value) === (mode === 'include')) values.push(value)
  }
  return normalizePivotRecordSelection({ mode, values })
}

/** Effective source-string mirror; shared Slicer fan-out uses getPivotSourceRecordSelection. */
export function getPivotSourceSelectedItems(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): string[] | undefined {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Value fields cannot provide source member selections')
  const selection = getPivotSourceRecordSelection(workbook, pivot, fieldId)
  if (!selection) return undefined
  const matches = compilePivotRecordSelection(selection), source = sourceSheet(workbook, pivot), values = new Set<string>()
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    const value = cellValue(source, row, field.sourceColumn)
    if (matches(value, sheetCellRecordValue(source.cells[`${row}:${field.sourceColumn}`], workbook.date1904))) values.add(String(value ?? ''))
  }
  return [...values]
}

export function setPivotLabelFilter(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, selectedItems: string[] | null,
  mode: PivotRefreshMode = 'worksheet', options: PivotManualFilterOptions = {}): void {
  assertPivotHierarchyRefreshMode(mode)
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Value fields cannot use label filters')
  if (!options || typeof options !== 'object' || Array.isArray(options)
    || Object.keys(options).some(key => !['keyMode', 'partialItems'].includes(key))
    || options.keyMode !== undefined && !['source', 'grouped'].includes(options.keyMode)
    || selectedItems !== null && (!Array.isArray(selectedItems) || selectedItems.some(value => typeof value !== 'string'))
    || options.partialItems !== undefined && (!Array.isArray(options.partialItems) || options.partialItems.some(value => typeof value !== 'string'))) {
    throw new TypeError('Invalid pivot manual filter items')
  }
  if (selectedItems === null) {
    if (options.partialItems?.length) throw new TypeError('All manual selection cannot contain partial items')
    if (replacePivotFilterCategory(pivot, field.id, 'member', {}, false)) refreshPivotTable(workbook, pivot, mode)
    return
  }
  const checked = new Set(selectedItems), partial = new Set(options.partialItems ?? [])
  if ([...partial].some(key => checked.has(key))) throw new TypeError('A Pivot item cannot be both checked and partial')
  if (options.keyMode !== 'grouped') {
    if (partial.size) throw new TypeError('Partial manual items require grouped keys')
    const items = [...checked].sort()
    if (replacePivotFilterCategory(pivot, field.id, 'member', { selectedItems: items }, true)) refreshPivotTable(workbook, pivot, mode)
    return
  }
  const keys = getPivotGroupedFieldItems(workbook, pivot, field.id)
  if ([...checked, ...partial].some(key => !keys.includes(key))) throw new TypeError('Invalid Pivot filter item')
  const source = sourceSheet(workbook, pivot), current = pivotMemberPredicate(field, workbook.date1904)
  const typedAuthority = field.recordSelection?.mode !== 'all' && field.recordSelection?.values.some(isRecordValue)
  const selected: PivotRecordValue[] = [], unselected: PivotRecordValue[] = [], seen = new Set<string>(), selectedLabels = new Set<string>()
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    const value = cellValue(source, row, field.sourceColumn), key = String(groupedLabel(field, value, workbook.date1904) ?? '')
    const typedValue = sheetCellRecordValue(source.cells[`${row}:${field.sourceColumn}`], workbook.date1904)
    const member = typedAuthority ? typedValue : value, identity = pivotRecordValueKey(member)
    const checkedValue = checked.has(key) || partial.has(key) && current(value, typedValue)
    if (checkedValue) selectedLabels.add(String(value ?? ''))
    if (!seen.has(identity)) {
      seen.add(identity)
      ;(checkedValue ? selected : unselected).push(member)
    }
  }
  const selectionMode = partial.size && field.recordSelection?.mode === 'exclude' ? 'exclude' : 'include'
  const values = selectionMode === 'exclude' ? unselected : selected
  if (partial.size && field.recordSelection && field.recordSelection.mode !== 'all' && field.recordSelection.mode === selectionMode) {
    for (const value of field.recordSelection.values) if (!seen.has(pivotRecordValueKey(value))) values.push(value)
  }
  const recordSelection = partial.size ? normalizePivotRecordSelection({ mode: selectionMode, values }) : undefined
  const state = { selectedItems: [...selectedLabels], groupedItems: keys.filter(key => checked.has(key)),
    ...(partial.size ? { partialItems: keys.filter(key => partial.has(key)), recordSelection } : {}) }
  if (replacePivotFilterCategory(pivot, field.id, 'member', state, true)) refreshPivotTable(workbook, pivot, mode)
}

export function setPivotSourceMemberFilter(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, items: string[] | null,
  mode: PivotRefreshMode = 'worksheet'): void {
  setPivotLabelFilter(workbook, pivot, fieldId, items, mode, { keyMode: 'source' })
}

export function setPivotRecordSelection(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, selection: PivotRecordSelection | null,
  mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const field = requirePivotField(pivot, fieldId), next = selection === null ? undefined : normalizePivotRecordSelection(selection)
  if (field.area === 'value') throw new Error('Raw record selections require a label field')
  const predicate = next ? compilePivotRecordSelection(next) : undefined, source = sourceSheet(workbook, pivot), mirror = new Set<string>()
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    const value = cellValue(source, row, field.sourceColumn)
    if (predicate?.(value, sheetCellRecordValue(source.cells[`${row}:${field.sourceColumn}`], workbook.date1904))) mirror.add(String(value ?? ''))
  }
  const restrictive = !!next && (next.mode === 'include' || next.mode === 'exclude' && next.values.length > 0)
  if (replacePivotFilterCategory(pivot, field.id, 'member', restrictive ? { recordSelection: next, selectedItems: [...mirror] } : {}, restrictive)) {
    refreshPivotTable(workbook, pivot, mode)
  }
}

export function getPivotDateFilter(pivot: PivotTableModel, fieldId: string): PivotDateFilter | undefined {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Date filters require a label field')
  return field.dateFilter ? normalizePivotDateFilter(field.dateFilter) : undefined
}

export function getPivotTimelineDateRange(pivot: PivotTableModel, fieldId: string): ITimelineRange | undefined {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Timeline date ranges require a label field')
  return field.timelineDateRange === undefined ? undefined : normalizeTimelineDateRange(field.timelineDateRange)
}

export function getPivotLabelConditionFilter(pivot: PivotTableModel, fieldId: string): PivotLabelConditionFilter | undefined {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Caption conditions require a label field')
  return field.labelFilter ? normalizePivotLabelConditionFilter(field.labelFilter) : undefined
}

function sourceDateSerial(sheet: SpreadsheetSheet, row: number, field: PivotFieldModel, date1904: boolean): number | undefined {
  const typed = sourceTimelineDateSerial(sheet, row, field, date1904)
  if (typed !== undefined) return typed
  const value = cellValue(sheet, row, field.sourceColumn)
  const format = classifySheetNumberFormat(sheet.cells[`${row}:${field.sourceColumn}`]?.style?.numberFormat ?? 'General')
  const hinted = field.dateGroupType !== undefined || ['date', 'datetime', 'time'].includes(format)
  if (typeof value === 'number' ? !hinted : typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}(?:[Tt ]|$)/.test(value.trim())) return undefined
  return parseTimelineDate(value, date1904)?.serial
}

/** Canonical Timeline filtering uses stored typed dates, including cached formula dates. */
function sourceTimelineDateSerial(sheet: SpreadsheetSheet, row: number, field: PivotFieldModel, date1904: boolean): number | undefined {
  const value = sheetCellRecordValue(sheet.cells[`${row}:${field.sourceColumn}`], date1904)
  return value.type === 'date' ? value.value : undefined
}

export function getPivotFieldFilterCapabilities(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): { supportsDateFilter: boolean; supportsTimelineRange: boolean; date1904: boolean } {
  const field = requirePivotField(pivot, fieldId), source = sourceSheet(workbook, pivot), date1904 = workbook.date1904 === true
  let supportsDateFilter = field.area !== 'value' && field.dateGroupType !== undefined
  let supportsTimelineRange = false
  if (field.area !== 'value') for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    if (sourceTimelineDateSerial(source, row, field, date1904) !== undefined) supportsTimelineRange = true
    if (!supportsDateFilter && sourceDateSerial(source, row, field, date1904) !== undefined) supportsDateFilter = true
    if (supportsDateFilter && supportsTimelineRange) break
  }
  return { supportsDateFilter, supportsTimelineRange, date1904 }
}

export function setPivotDateFilter(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, filter: PivotDateFilter | null,
  mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Date filters require a label field')
  if (filter === null) {
    if (clearPivotFieldFilterState(pivot, field.id, 'date')) refreshPivotTable(workbook, pivot, mode)
    return
  }
  const next = normalizePivotDateFilter(filter)
  if (!getPivotFieldFilterCapabilities(workbook, pivot, fieldId).supportsDateFilter) throw new Error('Date filters require a date source field')
  if (replacePivotFilterCategory(pivot, field.id, 'condition', { dateFilter: next }, true)) refreshPivotTable(workbook, pivot, mode)
}

/** Range and date conditions share one source category; the report's multiple-filter policy remains authoritative. */
export function setPivotTimelineDateRange(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, range: ITimelineRange | null,
  mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Timeline date ranges require a label field')
  if (range === null) {
    if (clearPivotFieldFilterState(pivot, field.id, 'date')) refreshPivotTable(workbook, pivot, mode)
    return
  }
  const next = normalizeTimelineDateRange(range)
  if (!getPivotFieldFilterCapabilities(workbook, pivot, fieldId).supportsTimelineRange) throw new Error('Timeline date ranges require a typed date source field')
  if (replacePivotFilterCategory(pivot, field.id, 'condition', { timelineDateRange: next }, true)) refreshPivotTable(workbook, pivot, mode)
}

/** Canonical Timeline conditions retain their typed-date authority beside the public Pivot condition. */
export function setPivotTimelineDateCondition(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, condition: ITimelineDateCondition | null,
  mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Timeline date conditions require a label field')
  if (condition === null) {
    if (clearPivotFieldFilterState(pivot, field.id, 'date')) refreshPivotTable(workbook, pivot, mode)
    return
  }
  const next = normalizeTimelineDateCondition(condition)
  if (!getPivotFieldFilterCapabilities(workbook, pivot, fieldId).supportsTimelineRange) throw new Error('Timeline date conditions require a typed date source field')
  if (replacePivotFilterCategory(pivot, field.id, 'condition', { dateFilter: timelineDateConditionToPivot(next), timelineDateCondition: next }, true)) {
    refreshPivotTable(workbook, pivot, mode)
  }
}

export function setPivotLabelConditionFilter(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, filter: PivotLabelConditionFilter | null,
  mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Caption conditions require a label field')
  const changed = filter === null ? clearPivotFieldFilterState(pivot, field.id, 'label')
    : replacePivotFilterCategory(pivot, field.id, 'condition', { labelFilter: normalizePivotLabelConditionFilter(filter) }, true)
  if (changed) refreshPivotTable(workbook, pivot, mode)
}

export function clearPivotFieldFilters(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  if (clearPivotFieldFilterState(pivot, fieldId, 'all')) refreshPivotTable(workbook, pivot, mode)
}

export function setPivotValueFilter(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, filter: PivotFieldFilter | null, mode: PivotRefreshMode = 'worksheet'): void {
  assertPivotHierarchyRefreshMode(mode)
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Value filters require a row, column, or filter field')
  if (filter && !pivot.fields.some((candidate) => candidate.id === filter.valueFieldId && candidate.area === 'value')) {
    throw new Error(`Value field not found: ${filter.valueFieldId}`)
  }
  const changed = filter ? replacePivotFilterCategory(pivot, field.id, 'value', { valueFilter: normalizePivotValueFilter(filter) }, true)
    : clearPivotFieldFilterState(pivot, field.id, 'value')
  if (changed) refreshPivotTable(workbook, pivot, mode)
}

/** Configure numeric buckets for a row/column/filter label field. Passing null removes grouping. */
export function setPivotNumberGroup(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, settings: PivotNumberGroup | null, mode: PivotRefreshMode = 'worksheet'): void {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Numeric grouping requires a label field')
  if (settings != null) validateNumberGroup(settings)
  const before = JSON.stringify(field)
  const next = { ...field, numberGroup: settings == null ? undefined : { ...settings } }
  if (settings != null) { next.manualGroups = undefined; next.dateGroupType = undefined }
  if (JSON.stringify(next) === before) return
  assertPivotFieldGroupingChange(workbook, pivot, field, next)
  Object.assign(field, next)
  if (JSON.stringify(field) !== before) refreshPivotTable(workbook, pivot, mode)
}

/** Select the calendar grouping mode used by date label fields. */
export function setPivotDateGroupingMode(workbook: WorkbookModel, pivot: PivotTableModel, groupingMode: PivotDateGroupingMode, mode: PivotRefreshMode = 'worksheet'): void {
  if (groupingMode !== 'derived' && groupingMode !== 'excelLike') throw new TypeError(`Invalid pivot date grouping mode: ${groupingMode}`)
  if ((pivot.dateGroupingMode ?? 'derived') === groupingMode) return
  const grouped = new Set(pivot.fields.filter(field => field.dateGroupType !== undefined).map(field => field.id))
  pivot.fields = pivot.fields.map(field => {
    if (!grouped.has(field.id)) return field
    const next = { ...field }
    delete next.dateGroupType
    delete next.groupedItems
    delete next.partialItems
    delete next.selectedItems
    delete next.labelFilter
    return next
  })
  if (pivot.collapseInfo && grouped.size) {
    const retained = { ...pivot.collapseInfo }
    for (const id of grouped) delete retained[id]
    pivot.collapseInfo = retained
  }
  pivot.dateGroupingMode = groupingMode
  refreshPivotTable(workbook, pivot, mode)
}

/** Configure a date bucket for a row/column/filter label field. */
export function setPivotDateGroupType(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, type: PivotDateGroupType | null, mode: PivotRefreshMode = 'worksheet'): void {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Date grouping requires a label field')
  if (type != null && !['year', 'quarter', 'month', 'day'].includes(type)) throw new TypeError(`Invalid pivot date group type: ${type}`)
  const before = JSON.stringify(field)
  const next = { ...field, dateGroupType: type == null ? undefined : type }
  if (type != null) { next.manualGroups = undefined; next.numberGroup = undefined }
  if (JSON.stringify(next) === before) return
  assertPivotFieldGroupingChange(workbook, pivot, field, next)
  Object.assign(field, next)
  if (JSON.stringify(field) !== before) refreshPivotTable(workbook, pivot, mode)
}

/** Excel-like calendar grouping entry point; requires the explicit mode to avoid accidental text parsing. */
export function setPivotExcelDateGroup(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, type: PivotDateGroupType, mode: PivotRefreshMode = 'worksheet'): void {
  if (pivot.dateGroupingMode !== 'excelLike') throw new Error('Excel-like date grouping requires date grouping mode excelLike')
  setPivotDateGroupType(workbook, pivot, fieldId, type, mode)
}

/** Set or clear manual member groups. Every non-empty group must contain at least two distinct members. */
export function setPivotManualGroups(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string, groups: PivotManualGroup[], mode: PivotRefreshMode = 'worksheet'): void {
  const field = requirePivotField(pivot, fieldId)
  if (field.area === 'value') throw new Error('Manual grouping requires a label field')
  const normalized = normalizeManualGroups(groups)
  const before = JSON.stringify(field)
  const next = { ...field, manualGroups: normalized.length ? normalized : undefined }
  if (normalized.length) { next.numberGroup = undefined; next.dateGroupType = undefined }
  if (JSON.stringify(next) === before) return
  assertPivotFieldGroupingChange(workbook, pivot, field, next)
  Object.assign(field, next)
  if (JSON.stringify(field) !== before) refreshPivotTable(workbook, pivot, mode)
}

export function refreshPivotTable(workbook: WorkbookModel, pivot: PivotTableModel, mode: PivotRefreshMode = 'worksheet'): void {
  if (!['worksheet', 'data-only', 'deferred'].includes(mode)) throw new TypeError('Invalid pivot refresh mode')
  if (mode !== 'deferred') renderPivotTable(workbook, pivot, mode)
  pivot.revision += 1
  if (mode === 'deferred' || pivotRenderingDeferred(workbook)) delete pivot.calculatedReport
  else if (pivot.calculatedReport) pivot.calculatedReport.revision = pivot.revision
}

export function renderPivotTable(workbook: WorkbookModel, pivot: PivotTableModel, mode: PivotRenderMode = 'worksheet'): PivotRenderResult {
  if (mode !== 'worksheet' && mode !== 'data-only') throw new TypeError('Invalid pivot render mode')
  if (pivotRenderingDeferred(workbook)) return { outputRange: pivot.outputRange,
    generatedCellKeys: pivot.generatedCellKeys ?? [], drillDownMap: pivot.drillDownMap ?? {} }
  const result = consumePivotCalculation(buildPivotOutputSteps(workbook, pivot))
  return applyPivotCalculation(workbook, pivot, result, mode)
}

/** Apply a complete, validated report to a detached workbook. */
export function applyPivotCalculation(workbook: WorkbookModel, pivot: PivotTableModel, result: PivotCalculationResult,
  mode: PivotRenderMode = 'worksheet'): PivotRenderResult {
  if (mode === 'data-only') {
    pivot.calculatedReport = { ...result, revision: pivot.revision }
    delete pivot.outputRange; delete pivot.generatedCellKeys; delete pivot.drillDownMap; delete pivot.axisOutput
    return { generatedCellKeys: [], drillDownMap: {} }
  }
  const target = targetSheet(workbook, pivot)
  delete pivot.calculatedReport
  if (!result.values.length) {
    removeGeneratedCells(target, pivot)
    pivot.outputRange = undefined
    pivot.generatedCellKeys = []
    pivot.drillDownMap = {}
    pivot.axisOutput = { rowAxis: [], columnAxis: [], headerRows: 0 }
    return { generatedCellKeys: [], drillDownMap: {} }
  }
  const output = {
    startRow: pivot.anchor.row,
    startCol: pivot.anchor.col,
    endRow: pivot.anchor.row + result.values.length - 1,
    endCol: pivot.anchor.col + result.values[0]!.length - 1,
  }
  ensureNoOutputConflict(workbook, pivot, output, target)
  removeGeneratedCells(target, pivot)
  const generatedCellKeys: string[] = []
  const presentation = preparePivotTableCellPresentation(pivot, result)
  const filterFields = new Map(pivotTableFilterCells({ ...pivot, outputRange: output,
    axisOutput: { rowAxis: result.rowAxis, columnAxis: result.columnAxis, headerRows: result.headerRows } })
    .map(cell => [`${cell.row}:${cell.col}`, cell.field.id]))
  for (let row = 0; row < result.values.length; row++) {
    for (let col = 0; col < result.values[row]!.length; col++) {
      const targetRow = output.startRow + row
      const targetCol = output.startCol + col
      const key = `${targetRow}:${targetCol}`
      const cell = createCell(targetRow, targetCol, result.values[row]![col] ?? null)
      const numberFormat = result.numberFormats[`${row}:${col}`]
      const indent = result.indentLevels[`${row}:${col}`]
      cell.authoredStyle = { ...presentation.style(row, col),
        ...(numberFormat ? { numberFormat } : {}), ...(indent ? { indent } : {}) }
      cell.style = resolveSheetCellStyle(target, targetRow, targetCol, cell, workbook)
      cell.styleMaterialized = true
      cell.display = formatSheetValue(cell.value, cell.style.numberFormat, workbook.date1904) ?? cell.display
      const pageFieldId = presentation.pageField(row, col)
      const filterFieldId = filterFields.get(key)
      cell.metadata = { pivotTableId: pivot.id, pivotGenerated: true, ...(pageFieldId ? { pivotPageFieldId: pageFieldId } : {}),
        ...(filterFieldId ? { pivotFilter: true, pivotFieldId: filterFieldId } : {}) }
      target.cells[key] = cell
      generatedCellKeys.push(key)
    }
  }
  pivot.outputRange = output
  pivot.generatedCellKeys = generatedCellKeys
  pivot.drillDownMap = result.drillDownMap
  pivot.axisOutput = { rowAxis: result.rowAxis, columnAxis: result.columnAxis, headerRows: result.headerRows }
  return { outputRange: output, generatedCellKeys, drillDownMap: result.drillDownMap }
}

export function getPivotTableAtCell(workbook: WorkbookModel, sheetId: string, row: number, col: number): PivotTableModel | undefined {
  return workbook.pivotTables?.find((pivot) => pivot.anchor.subUnitId === sheetId && pivot.outputRange && contains(pivot.outputRange, row, col))
}

export function pivotOutputValues(workbook: WorkbookModel, pivot: PivotTableModel): CellScalar[][] {
  const range = pivot.outputRange
  if (!range) return []
  const sheet = targetSheet(workbook, pivot)
  const result: CellScalar[][] = []
  for (let row = range.startRow; row <= range.endRow; row++) {
    const values: CellScalar[] = []
    for (let col = range.startCol; col <= range.endCol; col++) values.push(cellValue(sheet, row, col))
    result.push(values)
  }
  return result
}

/** The same calculation engine serves worksheet reports and owned chart reports. */
export interface PivotCalculationRuntime {
  records?: SourceRecord[]
  aggregateScope?: (field: PivotFieldModel, filters: PivotShowDataAsScope, peers?: { fieldId: string; items: readonly CellScalar[] }) => CellScalar
  maxOutputCells?: number
}
export function calculatePivotReport(workbook: WorkbookModel, pivot: PivotTableModel, runtime?: PivotCalculationRuntime): PivotCalculationResult {
  const cached = !runtime && cachedPivotCalculation(workbook, pivot)
  if (cached) return cached
  return consumePivotCalculation(buildPivotOutputSteps(workbook, pivot, runtime))
}
export async function calculatePivotReportAsync(workbook: WorkbookModel, pivot: PivotTableModel, runtime: PivotCalculationRuntime | undefined,
  scheduler: PivotCalculationScheduler): Promise<PivotCalculationResult> {
  scheduler.check()
  const cached = !runtime && cachedPivotCalculation(workbook, pivot)
  if (cached) return cached
  return consumePivotCalculationAsync(buildPivotOutputSteps(workbook, pivot, runtime), scheduler)
}

function cachedPivotCalculation(workbook: WorkbookModel, pivot: PivotTableModel): PivotCalculationResult | undefined {
  const cached = pivot.calculatedReport
  if (!cached || cached.revision !== pivot.revision) return undefined
  validatePivotCalculationConfig(workbook, pivot)
  const { values, headerRows, drillDownMap, numberFormats, indentLevels, rowAxis, columnAxis } = cached
  return { values, headerRows, drillDownMap, numberFormats, indentLevels, rowAxis, columnAxis }
}

function validatePivotCalculationConfig(workbook: WorkbookModel, pivot: PivotTableModel) {
  assertPivotTableLayoutOptions(pivot.options)
  getPivotSourceFields(workbook, pivot)
  const collapseInfo = normalizePivotCollapseInfo(pivot, pivot.collapseInfo ?? {})
  for (const field of pivot.fields) if (field.showDataAs !== undefined) {
    if (field.area !== 'value') throw new Error('Show Values As requires a value field')
    normalizePivotShowDataAs(pivot, field.showDataAs)
  }
  return collapseInfo
}

export function pivotDrillDown(
  workbook: WorkbookModel,
  pivot: PivotTableModel,
  row: number,
  col: number
): { headers: string[]; rows: CellScalar[][] } {
  validateIndex(row, 'pivot row offset')
  validateIndex(col, 'pivot column offset')
  const map = pivotDetailsForOutput(workbook, pivot)
  const entry = map[`${row}:${col}`] ?? map[`${pivot.anchor.row + row}:${pivot.anchor.col + col}`]
  return { headers: getPivotSourceFields(workbook, pivot).map(field => field.fieldName),
    rows: pivotDetailRecords(workbook, pivot, entry).map(record => record.values) }
}

function pivotDetailsForOutput(workbook: WorkbookModel, pivot: PivotTableModel): Record<string, PivotDrillDownEntry> {
  if (pivot.drillDownMap) return pivot.drillDownMap
  if (!pivot.outputRange) return {}
  const calculated = calculatePivotReport(workbook, pivot)
  // A native cache becomes actionable only if the current calculation describes the same cells.
  return equivalentModelData(calculated.values, pivotOutputValues(workbook, pivot)) ? calculated.drillDownMap : {}
}

function pivotDetailRecords(workbook: WorkbookModel, pivot: PivotTableModel, entry: PivotDrillDownEntry | undefined): SourceRecord[] {
  if (!entry) throw new RangeError('The selected pivot cell does not contain drill-down detail')
  const records = filteredSourceRecords(readSourceRecords(sourceSheet(workbook, pivot), pivot), pivot, workbook)
  return records.filter(record => matchesFilters(record, pivot, entry.fieldFilters, entry.fieldMembers))
}

export function pivotDrillDownSheetCells(workbook: WorkbookModel, pivot: PivotTableModel, row: number, col: number): Record<string, SpreadsheetCell> {
  validateIndex(row, 'pivot worksheet row')
  validateIndex(col, 'pivot worksheet column')
  const output = pivot.outputRange
  if (!output || !contains(output, row, col)) throw new RangeError('Cell is outside the pivot report')
  const records = pivotDetailRecords(workbook, pivot, pivotDetailsForOutput(workbook, pivot)[`${row - output.startRow}:${col - output.startCol}`])
  if (!records.length) throw new RangeError('The selected pivot cell has no source records')
  const cells: Record<string, SpreadsheetCell> = {}
  const source = sourceSheet(workbook, pivot)
  getPivotSourceFields(workbook, pivot).forEach((field, columnIndex) => {
    cells[`0:${columnIndex}`] = createCell(0, columnIndex, field.fieldName)
  })
  records.forEach((record, index) => record.values.forEach((value, column) => {
    const row = index + 1
    const original = source.cells[`${record.row}:${pivot.source.range.startCol + column}`]
    const cell = createCell(row, column, value)
    if (original) {
      cell.style.numberFormat = original.style.numberFormat
      cell.authoredStyle = { numberFormat: original.style.numberFormat }
      cell.display = formatSheetValue(value, cell.style.numberFormat, workbook.date1904) ?? cell.display
      cell.dataType = (original.formula ? original.cachedDataType : original.dataType) ?? cell.dataType
    }
    cells[`${row}:${column}`] = cell
  }))
  return cells
}

export function pivotFieldIds(pivot: PivotTableModel, area: PivotFieldArea): string[] {
  return pivot.fields.filter((field) => field.area === area).sort((a, b) => a.position - b.position).map((field) => field.id)
}

function* buildPivotOutputSteps(workbook: WorkbookModel, pivot: PivotTableModel, runtime?: PivotCalculationRuntime): PivotCalculationSteps<PivotCalculationResult> {
  let work = 0
  const collapseInfo = validatePivotCalculationConfig(workbook, pivot)
  const byId = new Map(pivot.fields.map((field) => [field.id, field]))
  const rows = sortedFields(pivot, 'row')
  const columns = sortedFields(pivot, 'column')
  const values = sortedFields(pivot, 'value')
  if (!values.length) return { values: [], headerRows: 0, drillDownMap: {}, numberFormats: {}, indentLevels: {}, rowAxis: [], columnAxis: [] }
  const records = runtime?.records ?? (yield* filteredSourceRecordSteps(workbook, pivot))

  const rowGroups = yield* groupPivotRecordSteps(records, rows, pivot, workbook.date1904)
  const colGroups = yield* groupPivotRecordSteps(records, columns, pivot, workbook.date1904)
  const aggregateCache = new Map<string, CellScalar>()
  const aggregateScope = (field: PivotFieldModel, filters: PivotShowDataAsScope, peers?: { fieldId: string; items: readonly CellScalar[] }): CellScalar => {
    if (runtime?.aggregateScope) return runtime.aggregateScope(field, filters, peers)
    const entries = Object.entries(filters).filter(([id]) => id !== peers?.fieldId).sort(([a], [b]) => a.localeCompare(b))
    const cacheKey = JSON.stringify([field.id, entries, peers])
    if (aggregateCache.has(cacheKey)) return aggregateCache.get(cacheKey)!
    const dimensions = entries.map(([id, label]) => ({ dimension: byId.get(id)!, label }))
    const peerDimension = peers ? byId.get(peers.fieldId) : undefined
    const peerItems = peers && new Set(peers.items)
    const labelOf = (record: SourceRecord, dimension: PivotFieldModel) => groupedLabel(dimension,
      record.values[dimension.sourceColumn - pivot.source.range.startCol] ?? null, workbook.date1904)
    const matching = records.filter(record => dimensions.every(({ dimension, label }) => dimension && Object.is(labelOf(record, dimension), label))
      && (!peers || peerDimension && peerItems!.has(labelOf(record, peerDimension))))
    const aggregate = aggregateValue(matching, field, pivot)
    aggregateCache.set(cacheKey, aggregate)
    return aggregate
  }
  const baseItems = (fieldId: string, filters: PivotShowDataAsScope): CellScalar[] => {
    const rowIndex = rows.findIndex(field => field.id === fieldId), fields = rowIndex >= 0 ? rows : columns
    const groups = rowIndex >= 0 ? rowGroups : colGroups, index = fields.findIndex(field => field.id === fieldId)
    if (index < 0) throw new Error('Show Values As base field is not available on the axes')
    const peers = groups.filter(group => fields.slice(0, index).every((field, level) =>
      !Object.hasOwn(filters, field.id) || Object.is(group.values[level], filters[field.id])))
    return [...new Set(peers.map(group => group.values[index] ?? null))]
  }
  const layout = pivotTableReportLayout(pivot), { valueRows, valueColumns, valueIndex, compact } = layout
  const subtotalAtTop = compact || pivot.options.layout === 'outline' && pivot.options.rowSubtotalPosition !== 'bottom'
  const emptyGroup = (): Group => ({ values: [], key: '[]', memberValues: {} })
  const rowAxis = rows.length ? (yield* projectPivotAxisSteps(rowGroups, rows, collapseInfo, pivot.options.showRowSubtotals, subtotalAtTop, compact)) : [{ group: emptyGroup() }]
  const colAxis = columns.length ? (yield* projectPivotAxisSteps(colGroups, columns, collapseInfo, pivot.options.showColSubtotals)) : [{ group: emptyGroup() }]
  const rowScopes: OutputRow[] = []
  for (const entry of rowAxis) { rowScopes.push({ ...entry, total: false }); if (++work % PIVOT_PLAN_CHUNK === 0) yield }
  if (pivot.options.showRowGrandTotal && rows.length) rowScopes.push({ group: null, total: true })
  const colScopes: OutputColumn[] = []
  for (const entry of colAxis) { colScopes.push({ ...entry, total: false }); if (++work % PIVOT_PLAN_CHUNK === 0) yield }
  if (pivot.options.showColGrandTotal && columns.length) colScopes.push({ group: null, total: true })
  const outputRows: OutputRow[] = valueRows ? (yield* expandPivotValuesAxisSteps(rowScopes, values, valueIndex)) : rowScopes
  const outputColumns: OutputColumn[] = valueRows ? colScopes : (yield* expandPivotValuesAxisSteps(colScopes, values, valueIndex))

  const { page, pageOffset, headerRows, rowHeaderCount } = layout
  const width = Math.max(page.columns, rowHeaderCount + Math.max(outputColumns.length, columns.length + Number(valueColumns)))
  // Allocate both the header and detail rows before populating the sparse output.
  // Pivot output is a rectangular range even when a field has no matching records.
  const outputCells = (headerRows + outputRows.length) * width
  if (!Number.isSafeInteger(outputCells) || outputCells > (runtime?.maxOutputCells ?? 2_000_000)) throw new RangeError('透视输出超过本次报告的内存预算。')
  const matrix: CellScalar[][] = []
  for (let row = 0; row < headerRows + outputRows.length; row++) {
    const cells: CellScalar[] = []
    for (let column = 0; column < width; column++) { cells.push(null); if (++work % PIVOT_PLAN_CHUNK === 0) yield }
    matrix.push(cells)
  }
  const drillDownMap: Record<string, PivotDrillDownEntry> = {}
  const numberFormats: Record<string, string> = {}
  const indentLevels: Record<string, number> = {}
  for (const item of page.fields) {
    matrix[item.row]![item.column] = item.field.displayName ?? item.field.name
    const selected = item.field.groupedItems ?? item.field.selectedItems
    // The fixed page view stores a value only for a single manual member.
    // Record/condition filters remain a status instead of an invented caption.
    if (selected?.length === 1 && !item.field.recordSelection) matrix[item.row]![item.column + 1] = selected[0]!
    if (++work % PIVOT_PLAN_CHUNK === 0) yield
  }
  const { compactLabelColumn, valueColumn, rowLabelColumn, columnMemberRow: columnLabelRow } = layout
  if (columns.length) {
    if (compact) matrix[pageOffset]![rowHeaderCount] = 'Column Labels'
    else {
      columns.forEach((field, index) => { matrix[pageOffset]![layout.columnTitleColumn(index)] = field.displayName ?? field.name })
      if (valueColumns) matrix[pageOffset]![rowHeaderCount + valueIndex] = 'Values'
    }
    if (values.length === 1 && rowHeaderCount > 0) matrix[pageOffset]![0] = values[0]!.displayName ?? values[0]!.name
  }
  if (compact) matrix[headerRows - 1]![compactLabelColumn] = 'Row Labels'
  else rows.forEach((field, index) => { matrix[headerRows - 1]![rowLabelColumn(index)] = field.displayName ?? field.name })
  if (valueRows) matrix[headerRows - 1]![valueColumn] = 'Values'
  for (let colIndex = 0; colIndex < outputColumns.length; colIndex++) {
    if (++work % PIVOT_PLAN_CHUNK === 0) yield
    const outputColumn = outputColumns[colIndex]!
    const targetColumn = rowHeaderCount + colIndex
    columns.forEach((_field, level) => {
      const value = outputColumn.group?.values[level] ?? null
      const targetHeaderRow = columnLabelRow(level)
      if (outputColumn.total) matrix[targetHeaderRow]![targetColumn] = level === 0 ? 'Grand total' : null
      else if (outputColumn.subtotalLevel === level) matrix[targetHeaderRow]![targetColumn] = `${value ?? ''} Total`
      else {
        const previous = outputColumns[colIndex - 1]
        const repeats = previous?.group && outputColumn.group && previous.subtotalLevel !== level
          && (!valueRows && valueIndex <= level ? previous.valueFieldId === outputColumn.valueFieldId : true)
          && outputColumn.group.values.slice(0, level + 1).length === level + 1
          && outputColumn.group.values.slice(0, level + 1).every((label, depth) => Object.is(label, previous.group!.values[depth]))
        const branch = level < columns.length - 1 && outputColumn.collapsedLevel !== level
        matrix[targetHeaderRow]![targetColumn] = repeats && (!pivot.options.repeatColLabels || !branch) ? null : value
      }
    })
    if (valueColumns || !columns.length && !valueRows) matrix[columns.length ? layout.columnValueRow : pageOffset]![targetColumn] = outputColumn.total
      ? (outputColumn.valueFieldId ? displayValueField(byId.get(outputColumn.valueFieldId)!, values.length) : 'Grand total')
      : outputColumn.valueFieldId ? displayValueField(byId.get(outputColumn.valueFieldId)!, values.length) : 'Value'
    else if (!columns.length) matrix[pageOffset]![targetColumn] = 'Value'
  }
  if (columns.length && valueColumns) {
    for (let i = 0; i < outputColumns.length; i++) {
      if (++work % PIVOT_PLAN_CHUNK === 0) yield
      const outputColumn = outputColumns[i]!
      if (outputColumn.total) matrix[layout.columnValueRow]![rowHeaderCount + i] = `Grand total ${displayValueField(byId.get(outputColumn.valueFieldId!)!, values.length)}`
    }
  }

  for (let rowIndex = 0; rowIndex < outputRows.length; rowIndex++) {
    if (++work % PIVOT_PLAN_CHUNK === 0) yield
    const outputRow = outputRows[rowIndex]!
    const targetRow = headerRows + rowIndex
    const rowFieldFilters: Record<string, CellScalar> = Object.create(null)
    const rowFieldMembers: Record<string, CellScalar[]> = Object.create(null)
    if (outputRow.group) rows.forEach((field, index) => {
      if (index >= outputRow.group!.values.length) return
      rowFieldFilters[field.id] = outputRow.group!.values[index] ?? null
      rowFieldMembers[field.id] = outputRow.group!.memberValues[field.id] ?? [outputRow.group!.values[index] ?? null]
    })
    if (compact) {
      const depth = (outputRow.group?.values.length ?? 0) - 1
      matrix[targetRow]![compactLabelColumn] = outputRow.total ? 'Grand total' : outputRow.group?.values[depth] ?? null
      if (depth > 0) indentLevels[`${targetRow}:${compactLabelColumn}`] = depth
      if (outputRow.parentHeaderLevel !== undefined) continue
    } else rows.forEach((_field, index) => {
      const value = outputRow.group?.values[index] ?? null
      const previous = outputRows[rowIndex - 1]
      const targetLabelColumn = rowLabelColumn(index)
      const repeats = previous?.group && outputRow.group && previous.subtotalLevel === undefined && outputRow.subtotalLevel === undefined
        && (!valueRows || index < valueIndex || previous.valueFieldId === outputRow.valueFieldId)
        && outputRow.group.values.slice(0, index + 1).every((label, level) => Object.is(label, previous.group!.values[level]))
      if (outputRow.total) matrix[targetRow]![targetLabelColumn] = index === 0 ? 'Grand total' : null
      else if (outputRow.subtotalLevel === index) matrix[targetRow]![targetLabelColumn] = `${value ?? ''} Total`
      else if (!pivot.options.repeatRowLabels && repeats) matrix[targetRow]![targetLabelColumn] = null
      else matrix[targetRow]![targetLabelColumn] = value
    })
    if (outputRow.valueFieldId && valueRows) {
      const valueField = byId.get(outputRow.valueFieldId)!
      matrix[targetRow]![valueColumn] = valueField.displayName ?? valueField.name
    }
    for (let colIndex = 0; colIndex < outputColumns.length; colIndex++) {
      if (++work % PIVOT_PLAN_CHUNK === 0) yield
      const outputColumn = outputColumns[colIndex]!
      const valueFieldId = valueRows ? outputRow.valueFieldId! : outputColumn.valueFieldId!
      const colFieldFilters: Record<string, CellScalar> = Object.create(null)
      const colFieldMembers: Record<string, CellScalar[]> = Object.create(null)
      if (outputColumn.group) columns.forEach((field, index) => {
        if (index >= outputColumn.group!.values.length) return
        colFieldFilters[field.id] = outputColumn.group!.values[index] ?? null
        colFieldMembers[field.id] = outputColumn.group!.memberValues[field.id] ?? [outputColumn.group!.values[index] ?? null]
      })
      const groupFilter = { ...rowFieldFilters, ...colFieldFilters }
      const groupMembers = { ...rowFieldMembers, ...colFieldMembers }
      const valueField = byId.get(valueFieldId)!
      const aggregate = aggregateScope(valueField, groupFilter)
      const cellColumn = rowHeaderCount + colIndex
      matrix[targetRow]![cellColumn] = applyPivotShowDataAs(valueField.showDataAs, { value: aggregate, rowFields: rows, columnFields: columns,
        rowFilters: rowFieldFilters, columnFilters: colFieldFilters, aggregate: (filters, peers) => aggregateScope(valueField, filters, peers), baseItems })
      const numberFormat = valueField.format ?? pivotShowDataAsNumberFormat(valueField.showDataAs)
      if (numberFormat) numberFormats[`${targetRow}:${cellColumn}`] = numberFormat
      drillDownMap[`${targetRow}:${cellColumn}`] = { fieldFilters: groupFilter, fieldMembers: groupMembers, valueFieldId }
    }
  }
  const resultRowAxis: PivotAxisOutputEntry[] = [], resultColumnAxis: PivotAxisOutputEntry[] = []
  for (let index = 0; index < outputRows.length; index++) {
    resultRowAxis.push(pivotAxisOutputEntry(outputRows[index]!, rows, headerRows + index))
    if (++work % PIVOT_PLAN_CHUNK === 0) yield
  }
  for (let index = 0; index < outputColumns.length; index++) {
    resultColumnAxis.push(pivotAxisOutputEntry(outputColumns[index]!, columns, rowHeaderCount + index))
    if (++work % PIVOT_PLAN_CHUNK === 0) yield
  }
  return { values: matrix, headerRows, drillDownMap, numberFormats, indentLevels, rowAxis: resultRowAxis, columnAxis: resultColumnAxis }
}

function pivotAxisOutputEntry(entry: OutputRow | OutputColumn, fields: readonly PivotFieldModel[], index: number): PivotAxisOutputEntry {
  const labels = entry.group ? [...entry.group.values] : [], included = fields.slice(0, labels.length)
  const fieldFilters = Object.fromEntries(included.map((field, level) => [field.id, labels[level] ?? null]))
  const fieldMembers = Object.fromEntries(included.map((field, level) => [field.id, [...(entry.group!.memberValues[field.id] ?? [labels[level] ?? null])]]))
  const fieldId = fields[labels.length - 1]?.id
  return { index, kind: entry.total ? 'grand-total' : entry.collapsedLevel !== undefined ? 'collapsed'
    : entry.subtotalLevel !== undefined ? 'subtotal' : 'parentHeaderLevel' in entry && entry.parentHeaderLevel !== undefined ? 'header' : 'detail',
    level: labels.length - 1, labels, fieldFilters, fieldMembers,
    ...(fieldId ? { fieldId } : {}), ...(entry.valueFieldId ? { valueFieldId: entry.valueFieldId } : {}) }
}

function filteredSourceRecords(records: SourceRecord[], pivot: PivotTableModel, workbook: WorkbookModel): SourceRecord[] {
  return consumePivotCalculation(filteredSourceRecordSteps(workbook, pivot, records))
}
function* filteredSourceRecordSteps(workbook: WorkbookModel, pivot: PivotTableModel, records?: SourceRecord[]): PivotCalculationSteps<SourceRecord[]> {
  const selected = yield* selectPivotSourceRecordSteps(workbook, pivot, records)
  return yield* filterPivotValueRecordSteps(selected, pivot, workbook)
}

/** Label/member/date predicates are shared by main-thread and Worker reports. */
export function selectPivotSourceRecords(workbook: WorkbookModel, pivot: PivotTableModel,
  records?: SourceRecord[]): SourceRecord[] {
  return consumePivotCalculation(selectPivotSourceRecordSteps(workbook, pivot, records))
}
export async function selectPivotSourceRecordsAsync(workbook: WorkbookModel, pivot: PivotTableModel,
  scheduler: PivotCalculationScheduler, records?: SourceRecord[]): Promise<SourceRecord[]> {
  return consumePivotCalculationAsync(selectPivotSourceRecordSteps(workbook, pivot, records), scheduler)
}
function* selectPivotSourceRecordSteps(workbook: WorkbookModel, pivot: PivotTableModel,
  records?: SourceRecord[]): PivotCalculationSteps<SourceRecord[]> {
  const dimensions = pivot.fields.filter(field => field.area !== 'value')
  const source = sourceSheet(workbook, pivot)
  const predicates = dimensions.map(field => ({ field, member: pivotMemberPredicate(field, workbook.date1904),
    label: field.labelFilter ? compilePivotLabelConditionFilter(field.labelFilter) : undefined,
    date: field.timelineDateRange ? compileTimelineSerialRange(field.timelineDateRange)
      : field.timelineDateCondition ? compileTimelineSerialCondition(field.timelineDateCondition)
        : field.dateFilter ? compilePivotDateFilter(field.dateFilter) : undefined }))
  const sourceRecords = records ?? (yield* readSourceRecordSteps(source, pivot)), selected: SourceRecord[] = []
  let work = 0
  for (const record of sourceRecords) {
    const accepted = predicates.every(({ field, member, label, date }) => {
      const value = record.values[field.sourceColumn - pivot.source.range.startCol] ?? null
      if (!member(value, sheetCellRecordValue(source.cells[`${record.row}:${field.sourceColumn}`], workbook.date1904))
        || label && !label(String(groupedLabel(field, value, workbook.date1904) ?? ''))) return false
      const serial = !date ? undefined : field.timelineDateRange || field.timelineDateCondition
        ? sourceTimelineDateSerial(source, record.row, field, workbook.date1904)
        : sourceDateSerial(source, record.row, field, workbook.date1904)
      return !date || serial !== undefined && date(serial)
    })
    if (accepted) selected.push(record)
    work += Math.max(1, predicates.length)
    if (work >= PIVOT_PLAN_CHUNK) { work = 0; yield }
  }
  return selected
}

export function filterPivotValueRecords(records: SourceRecord[], pivot: PivotTableModel, workbook: WorkbookModel,
  aggregate?: PivotCalculationRuntime['aggregateScope']): SourceRecord[] {
  return consumePivotCalculation(filterPivotValueRecordSteps(records, pivot, workbook, aggregate))
}
export async function filterPivotValueRecordsAsync(records: SourceRecord[], pivot: PivotTableModel, workbook: WorkbookModel,
  aggregate: PivotCalculationRuntime['aggregateScope'], scheduler: PivotCalculationScheduler): Promise<SourceRecord[]> {
  return consumePivotCalculationAsync(filterPivotValueRecordSteps(records, pivot, workbook, aggregate), scheduler)
}
function* filterPivotValueRecordSteps(records: SourceRecord[], pivot: PivotTableModel, workbook: WorkbookModel,
  aggregate?: PivotCalculationRuntime['aggregateScope']): PivotCalculationSteps<SourceRecord[]> {
  return yield* applyPivotValueFilterSteps(records, pivot.fields.filter(field => field.area !== 'value'),
    new Map(pivot.fields.map(field => [field.id, field])), pivot, workbook.date1904, aggregate)
}

export function pivotGroupedLabel(field: PivotFieldModel, value: CellScalar, date1904: boolean): CellScalar {
  return groupedLabel(field, value, date1904)
}

/** Cross-filter availability reuses the report's actual predicates, excluding every filter of this source field. */
export function getPivotSourceAvailableRows(workbook: WorkbookModel, pivot: PivotTableModel, fieldId: string): number[] {
  const report: PivotTableModel = { ...pivot, fields: pivot.fields.map(field => ({ ...field })) }
  clearPivotFieldFilterState(report, fieldId, 'all')
  return filteredSourceRecords(readSourceRecords(sourceSheet(workbook, report), report), report, workbook).map(record => record.row)
}

function* applyPivotValueFilterSteps(records: SourceRecord[], dimensionFields: PivotFieldModel[], byId: Map<string, PivotFieldModel>, pivot: PivotTableModel, date1904: boolean,
  aggregate?: PivotCalculationRuntime['aggregateScope']): PivotCalculationSteps<SourceRecord[]> {
  let work = 0
  const active = dimensionFields.filter((field) => field.valueFilter)
  if (!active.length) return records
  const keyOf = (label: CellScalar): string => typeof label === 'number' && Object.is(label, -0) ? 'number:-0' : JSON.stringify([typeof label, label])
  const decisions = new Map<string, Map<string, boolean>>()
  for (const field of active) {
    const filter = field.valueFilter!, valueField = byId.get(filter.valueFieldId)
    const groups = new Map<string, { label: CellScalar; records: SourceRecord[] }>()
    for (const record of records) {
      if (++work % PIVOT_PLAN_CHUNK === 0) yield
      const label = groupedLabel(field, record.values[field.sourceColumn - pivot.source.range.startCol] ?? null, date1904), key = keyOf(label)
      let group = groups.get(key)
      if (!group) { group = { label, records: [] }; groups.set(key, group) }
      if (!aggregate) group.records.push(record)
    }
    const accepted = new Map<string, boolean>()
    for (const [key, group] of groups) {
      if (++work % PIVOT_PLAN_CHUNK === 0) yield
      const value = !valueField ? null : aggregate ? aggregate(valueField, { [field.id]: group.label }) : aggregateValue(group.records, valueField, pivot)
      accepted.set(key, typeof value === 'number' && testPivotNumericFilter(value, filter))
    }
    decisions.set(field.id, accepted)
  }
  const selected: SourceRecord[] = []
  for (const record of records) {
    if (++work % PIVOT_PLAN_CHUNK === 0) yield
    const accepted = active.every((field) => {
      const label = groupedLabel(field, record.values[field.sourceColumn - pivot.source.range.startCol] ?? null, date1904)
      return decisions.get(field.id)?.get(keyOf(label)) === true
    })
    if (accepted) selected.push(record)
  }
  return selected
}

function* groupPivotRecordSteps(records: SourceRecord[], fields: PivotFieldModel[], pivot: PivotTableModel, date1904: boolean): PivotCalculationSteps<Group[]> {
  if (!fields.length) return []
  const result = new Map<string, Group>()
  const memberKeys = new Map<string, Map<string, Set<string>>>()
  const scalarKey = (value: CellScalar) => typeof value === 'number' && Object.is(value, -0) ? 'number:-0' : `${typeof value}:${JSON.stringify(value)}`
  let work = 0
  for (const record of records) {
    work += Math.max(1, fields.length)
    if (work >= PIVOT_PLAN_CHUNK) { work = 0; yield }
    const values = fields.map((field) => groupedLabel(field, record.values[field.sourceColumn - pivot.source.range.startCol] ?? null, date1904))
    const key = JSON.stringify(values)
    if (!result.has(key)) {
      const memberValues: Record<string, CellScalar[]> = Object.create(null)
      fields.forEach((field) => { memberValues[field.id] = [record.values[field.sourceColumn - pivot.source.range.startCol] ?? null] })
      result.set(key, { values, key, memberValues })
      memberKeys.set(key, new Map(fields.map(field => [field.id, new Set([scalarKey(memberValues[field.id]![0]!)])])) )
    } else {
      const group = result.get(key)!
      fields.forEach((field) => {
        const sourceValue = record.values[field.sourceColumn - pivot.source.range.startCol] ?? null
        const members = group.memberValues[field.id] ?? (group.memberValues[field.id] = [])
        const keys = memberKeys.get(key)!.get(field.id)!, valueKey = scalarKey(sourceValue)
        if (!keys.has(valueKey)) { keys.add(valueKey); members.push(sourceValue) }
      })
    }
  }
  const groups: Group[] = []
  for (const group of result.values()) { groups.push(group); if (++work % PIVOT_PLAN_CHUNK === 0) yield }
  return yield* orderPivotGroupSteps(groups, fields, 0)
}

function* orderPivotGroupSteps(groups: Group[], fields: PivotFieldModel[], level: number): PivotCalculationSteps<Group[]> {
  if (level >= fields.length) return groups
  const siblings = new Map<string, Group[]>()
  let work = 0
  for (const group of groups) {
    if (++work % PIVOT_PLAN_CHUNK === 0) yield
    const key = JSON.stringify(group.values[level])
    const members = siblings.get(key) ?? []
    members.push(group)
    siblings.set(key, members)
  }
  let ordered: Group[][] = []
  for (const members of siblings.values()) { ordered.push(members); if (++work % PIVOT_PLAN_CHUNK === 0) yield }
  const direction = fields[level]!.sort
  if (direction) ordered = yield* sortPivotCalculationItems(ordered, (first, second) => {
    const order = compareLabels(first[0]!.values[level] ?? null, second[0]!.values[level] ?? null)
    return direction === 'ascending' ? order : -order
  })
  const result: Group[] = []
  for (const members of ordered) for (const group of (yield* orderPivotGroupSteps(members, fields, level + 1))) {
    result.push(group); if (++work % PIVOT_PLAN_CHUNK === 0) yield
  }
  return result
}

function aggregateValue(records: SourceRecord[], field: PivotFieldModel, pivot: PivotTableModel): CellScalar {
  const index = field.sourceColumn - pivot.source.range.startCol
  function* values(): Generator<CellScalar | undefined> { for (const record of records) yield record.values[index] }
  return aggregatePivotValues(values(), field.aggregation ?? 'sum')
}

function readSourceRecords(sheet: SpreadsheetSheet, pivot: PivotTableModel): SourceRecord[] {
  return consumePivotCalculation(readSourceRecordSteps(sheet, pivot))
}
function* readSourceRecordSteps(sheet: SpreadsheetSheet, pivot: PivotTableModel): PivotCalculationSteps<SourceRecord[]> {
  const records: SourceRecord[] = []
  let work = 0
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    const values: CellScalar[] = []
    for (let col = pivot.source.range.startCol; col <= pivot.source.range.endCol; col++) {
      values.push(cellValue(sheet, row, col)); if (++work % PIVOT_PLAN_CHUNK === 0) yield
    }
    records.push({ row, values })
  }
  return records
}

function resolveField(workbook: WorkbookModel, pivot: PivotTableModel, value: string | number): PivotSourceFieldInfo {
  const fields = getPivotSourceFields(workbook, pivot)
  if (typeof value === 'number') validateIndex(value, 'pivot source field index')
  const field = typeof value === 'number' ? fields[value] : fields.find(candidate => candidate.fieldId === value)
  if (!field) throw new Error(`Pivot source field not found: ${value}`)
  return field
}

function sourceSheet(workbook: WorkbookModel, pivot: PivotTableModel): SpreadsheetSheet {
  if (workbook.id !== pivot.source.unitId) throw new Error('Pivot source workbook is not available')
  const sheet = workbook.sheets.find((candidate) => candidate.id === pivot.source.subUnitId)
  if (!sheet) throw new Error(`Pivot source worksheet not found: ${pivot.source.subUnitId}`)
  validateRange(pivot.source.range)
  if (pivot.source.range.endRow <= pivot.source.range.startRow) throw new RangeError('Pivot source must contain a header and at least one data row')
  if (pivot.source.range.endRow >= (sheet.rowCount ?? 1_048_576) || pivot.source.range.endCol >= (sheet.columnCount ?? 16_384)) throw new RangeError('Pivot source exceeds worksheet dimensions')
  return sheet
}

function targetSheet(workbook: WorkbookModel, pivot: PivotTableModel): SpreadsheetSheet {
  if (workbook.id !== pivot.anchor.unitId) throw new Error('Pivot target workbook is not available')
  const sheet = workbook.sheets.find((candidate) => candidate.id === pivot.anchor.subUnitId)
  if (!sheet) throw new Error(`Pivot target worksheet not found: ${pivot.anchor.subUnitId}`)
  return sheet
}

function cellValue(sheet: SpreadsheetSheet, row: number, col: number): CellScalar {
  const cell = sheet.cells[`${row}:${col}`]
  return cell?.value ?? null
}

function removeGeneratedCells(sheet: SpreadsheetSheet, pivot: PivotTableModel): void {
  for (const key of pivot.generatedCellKeys ?? []) {
    if (sheet.cells[key]?.metadata?.pivotTableId === pivot.id) delete sheet.cells[key]
  }
}

function ensureNoOutputConflict(workbook: WorkbookModel, pivot: PivotTableModel, range: CellRange, target: SpreadsheetSheet,
  generatedKeys = pivot.generatedCellKeys): void {
  if (range.endRow >= 1_048_576 || range.endCol >= 16_384) throw new RangeError('Pivot output exceeds worksheet bounds')
  if (pivot.source.subUnitId === pivot.anchor.subUnitId && overlaps(range, pivot.source.range)) throw new PivotOutputConflictError('Pivot output cannot overlap its source range')
  const allowed = new Set(generatedKeys ?? [])
  for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startCol; col <= range.endCol; col++) {
    const key = `${row}:${col}`
    const existing = target.cells[key]
    // Clearing a range leaves a sparse cell record with null content in the
    // public API. It must not keep an old pivot anchor blocked forever, while
    // formulas, values, and displayed text still count as real content.
    const hasContent = existing != null && (existing.value !== null || existing.formula !== null || existing.display !== '')
    if (hasContent && !allowed.has(key)) throw new PivotOutputConflictError(`Pivot output overlaps existing content at ${key}`)
  }
  for (const other of workbook.pivotTables ?? []) {
    if (other.id !== pivot.id && other.anchor.subUnitId === pivot.anchor.subUnitId && other.outputRange && overlaps(range, other.outputRange)) throw new PivotOutputConflictError(`Pivot output overlaps pivot table ${other.id}`)
  }
}

function matchesFilters(record: SourceRecord, pivot: PivotTableModel, fieldFilters: Record<string, CellScalar>, fieldMembers: Record<string, CellScalar[]> = {}): boolean {
  return Object.entries(fieldFilters).every(([fieldId, value]) => {
    const field = pivot.fields.find((candidate) => candidate.id === fieldId)
    if (!field) return false
    const sourceValue = record.values[field.sourceColumn - pivot.source.range.startCol] ?? null
    return (fieldMembers[fieldId] ?? [value]).some((member) => Object.is(member, sourceValue))
  })
}

function areaFields(pivot: PivotTableModel, area: PivotFieldArea, omitId?: string): PivotFieldModel[] {
  return pivot.fields.filter((field) => field.area === area && field.id !== omitId).sort((a, b) => a.position - b.position)
}

function sortedFields(pivot: PivotTableModel, area: PivotFieldArea): PivotFieldModel[] {
  return areaFields(pivot, area)
}

function requirePivotField(pivot: PivotTableModel, id: string): PivotFieldModel {
  const field = pivot.fields.find((candidate) => candidate.id === String(id))
  if (!field) throw new Error(`Pivot field not configured: ${id}`)
  return field
}

function reindexFields(pivot: PivotTableModel): void {
  for (const area of ['filter', 'row', 'column', 'value', 'hidden'] as const) areaFields(pivot, area).forEach((field, index) => { field.position = index })
}

function normalizePosition(position: number | undefined, length: number): number {
  if (position == null) return length
  if (!Number.isInteger(position) || position < 0 || position > length) throw new RangeError(`Invalid pivot field position: ${position}`)
  return position
}

function displayValueField(field: PivotFieldModel, count: number): string {
  return field.displayName ?? (count > 1 ? field.name : field.aggregation === 'count' ? `Count of ${field.name}` : field.name)
}

function compareLabels(a: CellScalar, b: CellScalar): number {
  if (typeof a === 'number' && typeof b === 'number') return a - b
  return String(a ?? '').localeCompare(String(b ?? ''), undefined, { numeric: true, sensitivity: 'base' })
}

function groupedLabel(field: PivotFieldModel, value: CellScalar, date1904 = false): CellScalar {
  if (field.manualGroups?.length) {
    const group = field.manualGroups.find((candidate) => candidate.members.some((member) => Object.is(member, value)))
    return group?.name ?? value
  }
  if (field.numberGroup && typeof value === 'number' && Number.isFinite(value)) {
    const { start, end, interval } = field.numberGroup
    if (value < start) return `< ${start}`
    if (value > end) return `> ${end}`
    const bucket = Math.min(Math.floor((value - start) / interval), Math.max(0, Math.ceil((end - start) / interval) - 1))
    const lower = start + bucket * interval
    const upper = Math.min(end, lower + interval)
    return `${formatGroupNumber(lower)}-${formatGroupNumber(upper)}`
  }
  if (field.dateGroupType) return dateGroupLabel(value, field.dateGroupType, date1904)
  return value
}

function showDataAsBaseItems(workbook: WorkbookModel, pivot: PivotTableModel, field: PivotFieldModel): CellScalar[] {
  const source = sourceSheet(workbook, pivot), items = new Set<CellScalar>()
  for (let row = pivot.source.range.startRow + 1; row <= pivot.source.range.endRow; row++) {
    items.add(groupedLabel(field, cellValue(source, row, field.sourceColumn), workbook.date1904))
  }
  return [...items]
}

function assertPivotFieldGroupingChange(workbook: WorkbookModel, pivot: PivotTableModel, field: PivotFieldModel, next: PivotFieldModel): void {
  const state = pivot.collapseInfo?.[field.id]
  if (state && typeof state === 'object') {
    assertPivotCollapseGroupingChange(state, showDataAsBaseItems(workbook, pivot, field), showDataAsBaseItems(workbook, pivot, next))
  }
}

function dateGroupLabel(value: CellScalar, type: PivotDateGroupType, date1904: boolean): CellScalar {
  const date = parseTimelineDate(value, date1904)
  if (!date) return value
  const { year, month, day } = date
  if (type === 'year') return String(year)
  if (type === 'quarter') return `${year} Q${Math.floor((month - 1) / 3) + 1}`
  if (type === 'month') return `${year}-${String(month).padStart(2, '0')}`
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`
}

function formatGroupNumber(value: number): string {
  return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(12)))
}

function validateNumberGroup(settings: PivotNumberGroup): void {
  if (![settings.start, settings.end, settings.interval].every(Number.isFinite)) throw new TypeError('Pivot number group bounds must be finite')
  if (settings.end <= settings.start) throw new RangeError('Pivot number group end must be greater than start')
  if (settings.interval <= 0) throw new RangeError('Pivot number group interval must be positive')
}

function normalizeManualGroups(groups: PivotManualGroup[]): PivotManualGroup[] {
  if (!Array.isArray(groups)) throw new TypeError('Pivot manual groups must be an array')
  const names = new Set<string>()
  const usedMembers: CellScalar[] = []
  return groups.map((group, index) => {
    if (!group || typeof group.name !== 'string' || !group.name.trim()) throw new TypeError(`Pivot manual group ${index} requires a name`)
    if (!Array.isArray(group.members) || group.members.length < 2) throw new RangeError(`Pivot manual group ${index} must contain at least two members`)
    if (group.members.some(member => member !== null && typeof member !== 'string' && typeof member !== 'boolean' && (typeof member !== 'number' || !Number.isFinite(member)))) {
      throw new TypeError('Pivot manual group members must be scalar source values')
    }
    const members = group.members.filter((member, memberIndex, all) => all.findIndex((candidate) => Object.is(candidate, member)) === memberIndex)
    if (members.length < 2) throw new RangeError(`Pivot manual group ${index} must contain at least two distinct members`)
    if (names.has(group.name.trim())) throw new Error('Pivot manual group names must be unique')
    if (members.some(member => usedMembers.some(used => Object.is(used, member)))) throw new Error('Pivot manual group members cannot overlap')
    names.add(group.name.trim())
    usedMembers.push(...members)
    return { name: group.name.trim(), members: [...members] }
  })
}

function overlaps(a: CellRange, b: CellRange): boolean {
  return !(a.endRow < b.startRow || a.startRow > b.endRow || a.endCol < b.startCol || a.startCol > b.endCol)
}

function contains(range: CellRange, row: number, col: number): boolean {
  return row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol
}

function validateRange(range: CellRange): void {
  validateIndex(range.startRow, 'source start row')
  validateIndex(range.startCol, 'source start column')
  validateIndex(range.endRow, 'source end row')
  validateIndex(range.endCol, 'source end column')
  if (range.endRow < range.startRow || range.endCol < range.startCol) throw new RangeError('Invalid pivot source range')
}

function validateIndex(value: number, name: string): void {
  if (!Number.isInteger(value) || value < 0) throw new RangeError(`${name} must be a non-negative integer`)
}
