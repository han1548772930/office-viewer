import type { PivotFieldModel, PivotRecordSelection } from '../domain/model.ts'
import { normalizeTimelineDateCondition, normalizeTimelineDateRange } from '../features/slicer/timeline-date-filter.ts'
import {
  normalizePivotDateFilter, normalizePivotLabelConditionFilter, normalizePivotRecordSelection, normalizePivotValueFilter,
  PIVOT_DATE_FILTER_OPERATORS, PIVOT_LABEL_CONDITION_OPERATORS,
} from '../features/pivot/services/pivot-filter-predicate.ts'
import { record } from './validation.ts'

function stringList(value: unknown): string[] | undefined {
  if (value === undefined) return undefined
  if (!Array.isArray(value) || value.some(item => typeof item !== 'string')) throw new TypeError('PIVOT_AUTHOR_MEMBER_LIST_INVALID')
  return [...value]
}

/** Field state that the native pivot layout does not expose through cache placements. */
export function readPivotFieldAuthorState(raw: Record<string, unknown>): Partial<PivotFieldModel> {
  const field: Partial<PivotFieldModel> = {}
  if (typeof raw.format === 'string') field.format = raw.format
  if (raw.sort === 'ascending' || raw.sort === 'descending') field.sort = raw.sort
  if (raw.selectedItems !== undefined) field.selectedItems = stringList(raw.selectedItems)
  if (raw.groupedItems !== undefined) field.groupedItems = stringList(raw.groupedItems)
  if (raw.partialItems !== undefined) field.partialItems = stringList(raw.partialItems)
  if (raw.recordSelection !== undefined) field.recordSelection = normalizePivotRecordSelection(raw.recordSelection as PivotRecordSelection)
  if (raw.timelineDateRange !== undefined) field.timelineDateRange = normalizeTimelineDateRange(raw.timelineDateRange)
  if (raw.timelineDateCondition !== undefined) field.timelineDateCondition = normalizeTimelineDateCondition(raw.timelineDateCondition)
  if (raw.dateFilter !== undefined) {
    const date = record(raw.dateFilter), operator = PIVOT_DATE_FILTER_OPERATORS.find(item => item === date.operator)
    const value = date.expected
    const expected: number | [number, number] | undefined = typeof value === 'number' ? value
      : Array.isArray(value) && value.length === 2 && typeof value[0] === 'number' && typeof value[1] === 'number' ? [value[0], value[1]] : undefined
    if (!operator || expected === undefined || (date.useWholeDay !== undefined && typeof date.useWholeDay !== 'boolean')) {
      throw new TypeError('PIVOT_AUTHOR_DATE_FILTER_INVALID')
    }
    field.dateFilter = normalizePivotDateFilter({ operator, expected, useWholeDay: date.useWholeDay })
  }
  if (raw.labelFilter !== undefined) {
    const label = record(raw.labelFilter), operator = PIVOT_LABEL_CONDITION_OPERATORS.find(item => item === label.operator)
    const value = label.expected
    const expected: string | [string, string] | undefined = typeof value === 'string' ? value
      : Array.isArray(value) && value.length === 2 && typeof value[0] === 'string' && typeof value[1] === 'string' ? [value[0], value[1]] : undefined
    if (!operator || expected === undefined) throw new TypeError('PIVOT_AUTHOR_LABEL_FILTER_INVALID')
    field.labelFilter = normalizePivotLabelConditionFilter({ operator, expected })
  }
  if (raw.valueFilter !== undefined) {
    const filter = record(raw.valueFilter)
    if (typeof filter.operator !== 'string' || typeof filter.expected !== 'number' || typeof filter.valueFieldId !== 'string'
      || (filter.expected2 !== undefined && typeof filter.expected2 !== 'number')) throw new TypeError('PIVOT_AUTHOR_VALUE_FILTER_INVALID')
    field.valueFilter = normalizePivotValueFilter({ operator: filter.operator as NonNullable<PivotFieldModel['valueFilter']>['operator'],
      expected: filter.expected, expected2: filter.expected2, valueFieldId: filter.valueFieldId })
  }
  return field
}
