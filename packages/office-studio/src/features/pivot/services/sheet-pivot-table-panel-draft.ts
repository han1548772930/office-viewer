import type { PivotFieldModel } from '../../../domain/model.ts'
import type { PivotPanelDraft, PivotPanelField } from './pivot-panel-state.ts'
import { adjustPivotTableValuesUiFieldEdit, pivotTableValuesUiFieldOrder } from './pivot-values-position-ui.ts'

export type SheetPivotTablePanelArea = 'filter' | 'column' | 'row' | 'value'
/** A measure and a dimension may use the same source. Only the dimension can be moved from the source menu. */
export function sheetPivotDimension(fields: readonly PivotFieldModel[], source: Pick<PivotPanelField, 'sourceColumn' | 'sourceFieldId'>) {
  return fields.find(field => field.area !== 'value' && field.sourceColumn === source.sourceColumn
    && (source.sourceFieldId === undefined || field.sourceFieldId === undefined || field.sourceFieldId === source.sourceFieldId))
}
export function sheetPivotHiddenFilter(field: PivotFieldModel | undefined) {
  return field?.area === 'hidden' && (field.selectedItems !== undefined || field.groupedItems !== undefined || !!field.partialItems?.length
    || field.recordSelection !== undefined && field.recordSelection.mode !== 'all' || !!field.timelineDateRange || !!field.timelineDateCondition
    || !!field.dateFilter || !!field.labelFilter || !!field.valueFilter)
}
const sourceKey = (field: PivotPanelField) => field.sourceFieldId ?? String(field.sourceColumn)

/** The release's source list has one item per data field, even for repeated measures. */
export function readSheetPivotTablePanelSourceFields(draft: PivotPanelDraft, search: string): PivotPanelField[] {
  const fields = new Map<string, PivotPanelField>()
  for (const field of draft.fields) if (!fields.has(sourceKey(field))) fields.set(sourceKey(field), field)
  const query = search.trim().toLocaleLowerCase()
  return [...fields.values()].filter(field => !query || field.fieldName.toLocaleLowerCase().includes(query))
}
export function sheetPivotTablePanelSourceChecked(draft: PivotPanelDraft, fieldId: string): boolean {
  const field = draft.fields.find(item => item.fieldId === fieldId)
  return !!field && draft.fields.some(item => sourceKey(item) === sourceKey(field) && item.area !== 'unused' && item.area !== 'hidden')
}
export function removeSheetPivotTablePanelSourceField(draft: PivotPanelDraft, fieldId: string): boolean {
  const field = draft.fields.find(item => item.fieldId === fieldId)
  if (!field) return false
  const previous = pivotTableValuesUiFieldOrder(draft)
  let changed = false
  for (const item of draft.fields) if (sourceKey(item) === sourceKey(field) && item.area !== 'unused') {
    item.area = 'unused'; item.showDataAs = null; changed = true
  }
  if (changed) adjustPivotTableValuesUiFieldEdit(draft, previous, fieldId)
  return changed
}
/** Source -> value creates another measure; source -> dimension moves a dimension or creates one beside existing measures. */
export function addSheetPivotTablePanelSourceField(draft: PivotPanelDraft, fieldId: string, area: SheetPivotTablePanelArea,
  createId: () => string, beforeFieldId?: string): boolean {
  const source = draft.fields.find(item => item.fieldId === fieldId)
  if (!source) return false
  const previous = pivotTableValuesUiFieldOrder(draft), related = draft.fields.filter(item => sourceKey(item) === sourceKey(source)),
    active = related.find(item => item.area !== 'unused' && item.area !== 'value')
  let field = area !== 'value' && active ? active : related.find(item => item.area === 'unused')
  if (!field) {
    const id = createId()
    if (!id.trim() || draft.fields.some(item => item.fieldId === id)) throw new Error('新的透视字段标识无效或重复。')
    field = { ...source, fieldId: id, area: 'unused', aggregation: 'sum', sort: undefined,
      displayName: undefined, format: undefined, showDataAs: null }
    draft.fields.push(field)
  } else if (field.area === 'unused') {
    field.aggregation = 'sum'; field.sort = undefined; field.displayName = undefined; field.format = undefined; field.showDataAs = null
  }
  const current = draft.fields.indexOf(field)
  draft.fields.splice(current, 1)
  field.area = area
  if (area !== 'value') field.showDataAs = null
  const before = beforeFieldId ? draft.fields.findIndex(item => item.fieldId === beforeFieldId && item.area === area) : -1
  draft.fields.splice(before < 0 ? draft.fields.length : before, 0, field)
  adjustPivotTableValuesUiFieldEdit(draft, previous, field.fieldId)
  return true
}
