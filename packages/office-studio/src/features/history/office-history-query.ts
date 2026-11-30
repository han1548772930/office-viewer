import type { DocumentModel, WorkbookModel } from '../../domain/model'
import type { SyncValue } from '../collaboration/office-server-protocol'
import { createOfficeHistoryLocator, decodeOfficeHistoryPointer, type OfficeHistoryChange,
  type OfficeHistoryChangeKind, type OfficeHistoryDifference, type OfficeHistoryLocation } from './office-history-diff'

export interface OfficeHistoryQuery {
  kind?: OfficeHistoryChangeKind
  sheetId?: string
  search?: string
  offset?: number
  limit?: number
}

export interface OfficeHistoryQueryItem {
  index: number
  change: OfficeHistoryChange
  before?: OfficeHistoryLocation
  after?: OfficeHistoryLocation
}

function valueContains(value: SyncValue | undefined, search: string): boolean {
  if (value === undefined) return false
  if (value === null || typeof value !== 'object') return String(value).toLowerCase().includes(search)
  if (Array.isArray(value)) return value.some(item => valueContains(item, search))
  return Object.entries(value).some(([key, item]) => key.toLowerCase().includes(search) || valueContains(item, search))
}

/** Preparing navigation uses the model from each confirmed revision. Querying
 * only reads the prepared rows and never requests a new comparison job. */
export function prepareOfficeHistoryQuery(
  difference: OfficeHistoryDifference,
  before: DocumentModel | WorkbookModel,
  after: DocumentModel | WorkbookModel,
) {
  const locateBefore = createOfficeHistoryLocator(before)
  const locateAfter = createOfficeHistoryLocator(after)
  const worksheets = new Map<string, string>()
  if (before.kind === 'workbook') for (const sheet of before.sheets) worksheets.set(sheet.id, sheet.name)
  if (after.kind === 'workbook') for (const sheet of after.sheets) worksheets.set(sheet.id, sheet.name)
  const changedSheets = new Set<string>()
  const items = difference.changes.map((change, index): OfficeHistoryQueryItem => {
    const left = change.before !== undefined ? locateBefore(change, 'before') : undefined
    const right = change.after !== undefined ? locateAfter(change, 'after') : undefined
    if (left?.kind === 'sheet') changedSheets.add(left.sheetId)
    if (right?.kind === 'sheet') changedSheets.add(right.sheetId)
    return { index, change, before: left, after: right }
  })
  const scopes = Array.from(worksheets, ([sheetId, label]) => ({ sheetId, label }))
    .filter(scope => changedSheets.has(scope.sheetId))

  function matches(item: OfficeHistoryQueryItem, options: OfficeHistoryQuery, search: string): boolean {
    if (options.kind && item.change.kind !== options.kind) return false
    if (options.sheetId && !(item.before?.kind === 'sheet' && item.before.sheetId === options.sheetId)
      && !(item.after?.kind === 'sheet' && item.after.sheetId === options.sheetId)) return false
    if (!search) return true
    const { change } = item
    return [item.before?.label, item.after?.label, ...decodeOfficeHistoryPointer(change.path),
      ...(change.beforePath ? decodeOfficeHistoryPointer(change.beforePath) : [])]
      .some(value => value?.toLowerCase().includes(search))
      || valueContains(change.before, search) || valueContains(change.after, search)
  }

  function matchingIndices(options: Omit<OfficeHistoryQuery, 'offset' | 'limit'>): number[] {
    const search = options.search?.trim().toLowerCase() ?? ''
    return items.filter(item => matches(item, options, search)).map(item => item.index)
  }

  function query(options: OfficeHistoryQuery = {}) {
    const offset = options.offset ?? 0
    const limit = options.limit ?? 100
    if (!Number.isSafeInteger(offset) || offset < 0 || !Number.isSafeInteger(limit) || limit < 1 || limit > 1000) {
      throw new RangeError('历史差异的分页参数无效。')
    }
    const indices = matchingIndices(options)
    return { total: indices.length, items: indices.slice(offset, offset + limit).map(index => items[index]!) }
  }

  return { scopes, item: (index: number): OfficeHistoryQueryItem | undefined => items[index], matchingIndices, query }
}
