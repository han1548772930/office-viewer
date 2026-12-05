import type { SheetLegacySortHint, SheetSortDirection, SheetSortOrientation, SheetWorksheetSortState } from '../domain/model.ts'
import { assertSheetCommandRanges } from '../features/sheet-workbench/sheet-range-command.ts'
import { normalizeSheetSortPredicate, sheetSortLevelKey } from '../features/sheet-sort-filter/sheet-sort-predicate.ts'
import { array, finite, record } from './validation.ts'

function orientation(value: unknown): SheetSortOrientation | undefined {
  return value === 'leftToRight' || value === 'topToBottom' ? value : undefined
}
function direction(value: unknown): SheetSortDirection | undefined {
  return value === 'ascending' || value === 'descending' ? value : undefined
}

/** A malformed hint must not make the worksheet unreadable or mutate its cells. */
export function normalizeWorksheetSortState(value: unknown): SheetWorksheetSortState | undefined {
  const state = record(value), axis = orientation(state.orientation), keys = array(state.criteria)
  if (!axis || keys.length < 1 || keys.length > 64 || typeof state.caseSensitive !== 'boolean') return undefined
  const source = record(state.range)
  const range = { startRow: finite(source.startRow, -1), endRow: finite(source.endRow, -1),
    startCol: finite(source.startCol, -1), endCol: finite(source.endCol, -1) }
  try { assertSheetCommandRanges([range]) } catch { return undefined }
  const start = axis === 'leftToRight' ? range.startRow : range.startCol
  const end = axis === 'leftToRight' ? range.endRow : range.endCol
  const criteria: SheetWorksheetSortState['criteria'] = [], seen = new Set<string>()
  for (const item of keys) {
    const key = record(item), column = finite(key.column, -1), order = direction(key.direction)
    let by: ReturnType<typeof normalizeSheetSortPredicate>
    try { by = normalizeSheetSortPredicate(key.by) } catch { return undefined }
    const identity = sheetSortLevelKey(column, by)
    if (!order || !Number.isSafeInteger(column) || column < start || column > end || seen.has(identity)) return undefined
    criteria.push({ column, direction: order, ...(by ? { by } : {}) }); seen.add(identity)
  }
  return { range, orientation: axis, criteria, caseSensitive: state.caseSensitive }
}

/** Legacy labels intentionally remain unresolved until a range is confirmed. */
export function normalizeLegacySortHint(value: unknown): SheetLegacySortHint | undefined {
  const state = record(value), axis = orientation(state.orientation), raw = array(state.keys)
  if (!axis || raw.length < 1 || raw.length > 64 || typeof state.caseSensitive !== 'boolean') return undefined
  const keys: SheetLegacySortHint['keys'] = []
  for (const item of raw) {
    const key = record(item), order = direction(key.direction)
    if (!order || typeof key.label !== 'string' || !key.label.trim() || new TextEncoder().encode(key.label).byteLength > 256) return undefined
    keys.push({ label: key.label.trim(), direction: order })
  }
  return { keys, orientation: axis, caseSensitive: state.caseSensitive }
}
