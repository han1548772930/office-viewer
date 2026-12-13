import { equivalentModelData } from '../platform/commands/model-equivalence.ts'
import { readTimelineReportFilterState } from '../features/slicer/timeline-state.ts'
import { effectiveTimelineDateRange } from '../features/slicer/timeline-date-filter.ts'
import type { TimelineDateFilterState } from '../domain/timeline-filters.ts'
import type { SheetDrawingRef, SheetDrawingState } from '../domain/sheet-drawings.ts'
import { drawingAffineBounds, drawingAffineFromFrame, normalizeDrawingAffineGeometry } from '../domain/drawing-affine.ts'
import type { PivotTableModel, SheetSlicerCacheOptions, SlicerCacheModel, SlicerModel, SlicerType, TimelineLevel, WorkbookModel } from '../domain/model.ts'
import type { TimelineDateFilterOperator } from '../domain/timeline-filters.ts'
import { getRecordValueKey, type RecordValue } from '../domain/record-value.ts'
import { captureSlicerDrawing } from '../features/slicer/slicer-drawing.ts'
import { ensurePivotCache, findSlicerReportField, resolvePivotCacheId, SlicerConnectionError } from '../features/slicer/slicer-connections.ts'
import { parseTimelineDate } from '../features/slicer/timeline-date.ts'
import { sheetClipboardObjectAxes } from '../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../rendering/spreadsheet/layout.ts'
import { array, record, text } from './validation.ts'
import { unboundSlicerFragments } from './slicerSourceRetention.ts'

type Source = Record<string, unknown>
type Drawing = NonNullable<SlicerModel['drawing']>
const EMU_PER_CSS_PIXEL = 9525
const MAX_EXCEL_COLS = 16_384
const MAX_EXCEL_ROWS = 1_048_576
const NATIVE_TIMELINE_LEVELS: readonly TimelineLevel[] = ['year', 'quarter', 'month', 'day']

function integer(value: unknown, minimum = 0, maximum = Number.MAX_SAFE_INTEGER): number | undefined {
  const number = typeof value === 'string' && /^-?\d+$/.test(value) ? Number(value) : value
  return typeof number === 'number' && Number.isSafeInteger(number) && number >= minimum && number <= maximum ? number : undefined
}

function officeBool(value: unknown): boolean | undefined {
  if (value === '1' || value === 'true') return true
  if (value === '0' || value === 'false') return false
}

function styleName(kind: SlicerType, value: unknown): string | undefined {
  if (typeof value !== 'string' || !value.length) return undefined
  return kind === 'timeline' ? value.replace(/^TimeSlicerStyle(?=(?:Light|Dark)\d+$)/, 'TimelineStyle') : value
}

function memberValue(raw: unknown, date1904: boolean): RecordValue | undefined {
  const { kind, value } = record(raw)
  if (kind === 'blank') return { type: 'blank' }
  if (typeof value !== 'string') return undefined
  if (kind === 'string' || kind === 'error') return { type: kind, value }
  if (kind === 'boolean') {
    const flag = officeBool(value)
    return flag === undefined ? undefined : { type: 'boolean', value: flag }
  }
  if (kind === 'date') {
    const serial = parseTimelineDate(value, date1904)?.serial
    return serial === undefined ? undefined : { type: 'date', value: serial }
  }
  if (kind === 'number' && value.trim() && Number.isFinite(Number(value))) return { type: 'number', value: Number(value) }
}

function cacheOptions(value: unknown): SheetSlicerCacheOptions {
  const raw = record(value), result: SheetSlicerCacheOptions = {}
  if (raw.sortOrder === 'ascending' || raw.sortOrder === 'descending') result.sortOrder = raw.sortOrder
  if (raw.crossFilter === 'none' || raw.crossFilter === 'showItemsWithDataAtTop'
    || raw.crossFilter === 'showItemsWithNoData') result.crossFilter = raw.crossFilter
  const lists = officeBool(raw.customListSort), hide = officeBool(raw.hideItemsWithNoData)
  if (lists !== undefined) result.customListSort = lists
  if (hide !== undefined) result.hideItemsWithNoData = hide
  return result
}

function readMarker(value: unknown): Drawing['from'] | undefined {
  const raw = record(value)
  const row = integer(raw.row, 0, MAX_EXCEL_ROWS - 1), column = integer(raw.column, 0, MAX_EXCEL_COLS - 1)
  const rowEmu = integer(raw.rowEmu, -Number.MAX_SAFE_INTEGER), columnEmu = integer(raw.columnEmu, -Number.MAX_SAFE_INTEGER)
  if (row === undefined || column === undefined || rowEmu === undefined || columnEmu === undefined) return undefined
  return { row, column, offsetX: columnEmu / EMU_PER_CSS_PIXEL, offsetY: rowEmu / EMU_PER_CSS_PIXEL }
}

function setViewGeometry(workbook: WorkbookModel, view: SlicerModel, native: Source): boolean {
  const sheet = workbook.sheets.find(sheet => sheet.id === view.hostSheetId)
  if (!sheet) return false
  const frame = record(native.frame), from = readMarker(native.from), to = readMarker(native.to)
  const anchorType = native.anchorType === 'none' || native.anchorType === 'position' ? native.anchorType : 'both'
  let bounds: ReturnType<typeof drawingAffineBounds>
  // A composed group transform already describes the child in sheet space.
  // Outer anchor markers can be absent or describe an unrelated group extent.
  if (native.drawingGeometry !== undefined) {
    try { view.drawingGeometry = normalizeDrawingAffineGeometry(native.drawingGeometry) }
    catch { return false }
    bounds = drawingAffineBounds(view.drawingGeometry)
  } else {
    const axes = sheetClipboardObjectAxes(workbook, sheet)
    const markerX = from ? axes.columns.offset(from.column) + from.offsetX : undefined
    const markerY = from ? axes.rows.offset(from.row) + from.offsetY : undefined
    const nativeX = integer(frame.x, -Number.MAX_SAFE_INTEGER), nativeY = integer(frame.y, -Number.MAX_SAFE_INTEGER)
    const frameX = nativeX === undefined ? undefined : nativeX / EMU_PER_CSS_PIXEL
    const frameY = nativeY === undefined ? undefined : nativeY / EMU_PER_CSS_PIXEL
    const useFrame = anchorType === 'none' || !!frame.rotation && integer(frame.width, 1) !== undefined && integer(frame.height, 1) !== undefined
    const left = useFrame ? frameX ?? markerX : markerX ?? frameX
    const top = useFrame ? frameY ?? markerY : markerY ?? frameY
    if (left === undefined || top === undefined) return false
    const endX = to ? axes.columns.offset(to.column) + to.offsetX : undefined
    const endY = to ? axes.rows.offset(to.row) + to.offsetY : undefined
    const width = (integer(frame.width, 1) ?? 0) / EMU_PER_CSS_PIXEL || (endX === undefined ? 0 : endX - left)
    const height = (integer(frame.height, 1) ?? 0) / EMU_PER_CSS_PIXEL || (endY === undefined ? 0 : endY - top)
    if (!(width > 0 && height > 0 && width <= 100_000 && height <= 100_000)) return false
    const rotation = (integer(frame.rotation, -21_600_000, 21_600_000) ?? 0) / 60_000
    if (rotation || frame.flipH === true || frame.flipV === true) {
      const geometry = drawingAffineFromFrame({ left, top, width, height }, rotation)
      const basis = geometry.matrix
      if (frame.flipH === true) { basis.e += basis.a * width; basis.f += basis.b * width; basis.a *= -1; basis.b *= -1 }
      if (frame.flipV === true) { basis.e += basis.c * height; basis.f += basis.d * height; basis.c *= -1; basis.d *= -1 }
      view.drawingGeometry = geometry
    }
    bounds = view.drawingGeometry ? drawingAffineBounds(view.drawingGeometry) : { left, top, width, height }
  }
  view.layout = { ...bounds, left: bounds.left + GRID_HEADER_WIDTH, top: bounds.top + GRID_HEADER_HEIGHT }
  const placement = captureSlicerDrawing(workbook, view, view.layout, anchorType)
  view.drawing = { ...placement, keepRatio: typeof native.keepRatio === 'boolean' ? native.keepRatio : placement.keepRatio,
    // The outer group's markers span all its children. A flattened child must
    // own its own cell markers on the first save and on subsequent resizes.
    from: native.drawingGeometry ? placement.from : from ?? placement.from,
    to: native.drawingGeometry ? placement.to : to ?? placement.to, zIndex: integer(native.order) }
  view.position = { row: view.drawing.from.row, column: view.drawing.from.column }
  view.size = { rows: Math.max(1, view.drawing.to.row - view.position.row), columns: Math.max(1, view.drawing.to.column - view.position.column) }
  return true
}

function setViewProperties(view: SlicerModel, native: Source, date1904: boolean): void {
  const raw = record(native.attributes)
  if (typeof raw.caption === 'string') view.caption = raw.caption
  const style = styleName(view.type, raw.style)
  if (style !== undefined) view.style = style
  if (view.type === 'slicer') {
    const start = integer(raw.startItem, 0, 0xffffffff), count = integer(raw.columnCount, 1, 20_000)
    const rowHeight = integer(raw.rowHeight, 1, 0xffffffff), show = officeBool(raw.showCaption), locked = officeBool(raw.lockedPosition)
    if (start !== undefined) view.startItem = start
    if (count !== undefined) view.columnCount = count
    if (rowHeight !== undefined) view.rowHeight = rowHeight / EMU_PER_CSS_PIXEL
    if (show !== undefined) view.showCaption = show
    if (locked !== undefined) view.lockedPosition = locked
    return
  }
  const level = integer(raw.level, 0, 3), selection = integer(raw.selectionLevel, 0, 3)
  if (level !== undefined) view.level = NATIVE_TIMELINE_LEVELS[level]
  if (selection !== undefined) view.selectionLevel = NATIVE_TIMELINE_LEVELS[selection]
  const scroll = typeof raw.scrollPosition === 'string' ? parseTimelineDate(raw.scrollPosition, date1904)?.serial : undefined
  if (scroll !== undefined) view.scrollPosition = scroll
  for (const key of ['showHeader', 'showSelectionLabel', 'showTimeLevel', 'showHorizontalScrollbar'] as const) {
    const flag = officeBool(raw[key])
    if (flag !== undefined) view[key] = flag
  }
}

function only<T>(values: T[] | undefined): T | undefined {
  return values?.length === 1 ? values[0] : undefined
}

function boundPivotReports(workbook: WorkbookModel, raw: Source, sheetNames: Source): PivotTableModel[] {
  const path = text(raw.pivotCachePath), reports: PivotTableModel[] = [], seen = new Set<string>()
  for (const reference of array(raw.reports).map(record)) {
    const id = integer(reference.officeSheetId, 1)
    const sheet = id === undefined ? undefined : only(workbook.sheets.filter(sheet => sheet.name === sheetNames[id]))
    if (!sheet || !text(reference.name)) return []
    const pivot = only(workbook.pivotTables?.filter(report => report.anchor.subUnitId === sheet.id && report.name === reference.name
      && (!path || report.pivotCacheId === 'office-pivot-cache:' + path)))
    if (!pivot) return []
    const key = JSON.stringify([sheet.id, pivot.id])
    if (seen.has(key)) return []
    seen.add(key); reports.push(pivot)
  }
  return reports
}

// Cache normalization assigns canonical field IDs. Stage just the mutable
// field lists so a failed connection cannot edit a different report.
function stageReports(workbook: WorkbookModel, reports: PivotTableModel[]) {
  const copies = reports.map(report => ({ ...report, fields: report.fields.map(field => ({ ...field })) }))
  const first = copies[0]
  if (!first) return undefined
  try {
    const id = resolvePivotCacheId(workbook, first)
    const existing = workbook.pivotCaches?.filter(cache => cache.id === id) ?? []
    if (existing.length > 1) return undefined
    const fields = existing[0]?.fields ?? []
    if (new Set(fields.map(field => field.id)).size !== fields.length
      || new Set(fields.map(field => field.sourceColumn)).size !== fields.length) return undefined
    const shadow = { ...workbook, pivotCaches: existing.map(cache => ({ ...cache })) }
    const cache = ensurePivotCache(shadow, first)
    for (const report of copies.slice(1)) {
      if (resolvePivotCacheId(workbook, report) !== id) return undefined
      ensurePivotCache(shadow, report)
    }
    function commit() {
      if (existing[0]) Object.assign(existing[0], cache)
      else (workbook.pivotCaches ??= []).push(cache)
      copies.forEach((copy, index) => {
        const original = reports[index]!
        original.pivotCacheId = copy.pivotCacheId
        copy.fields.forEach((field, i) => {
          const current = original.fields[i]
          if (current) current.sourceFieldId = field.sourceFieldId
          else original.fields.push(field)
        })
      })
    }
    return { cache, copies, commit }
  } catch (error) {
    if (error instanceof SlicerConnectionError || error instanceof TypeError) return undefined
    throw error
  }
}

const timelineOperators = new Map<string, readonly [TimelineDateFilterOperator, string, string?]>([
  ['dateBetween', ['between', 'greaterThanOrEqual', 'lessThanOrEqual']],
  ['dateNotBetween', ['notBetween', 'lessThan', 'greaterThan']],
  ['dateEqual', ['equal', 'equal']], ['dateNotEqual', ['notEqual', 'notEqual']],
  ['dateNewerThan', ['newerThan', 'greaterThan']], ['dateNewerThanOrEqual', ['newerThanOrEqual', 'greaterThanOrEqual']],
  ['dateOlderThan', ['olderThan', 'lessThan']], ['dateOlderThanOrEqual', ['olderThanOrEqual', 'lessThanOrEqual']],
] as const)

/** The whole-day predicate compares integral day numbers. Only here can
 * strict and inclusive endpoints be exchanged by shifting exactly one day. */
function wholeDayComparison(model: SlicerCacheModel, outside: boolean, operators: unknown[], values: number[], date1904: boolean): boolean {
  const left = outside ? 'lessThan' : 'greaterThan'
  const right = outside ? 'greaterThan' : 'lessThan'
  const isLeft = (value: unknown) => value === left || value === left + 'OrEqual'
  const lo = isLeft(operators[0]) ? 0 : 1, hi = 1 - lo
  if (!isLeft(operators[lo]) || operators[hi] !== right && operators[hi] !== right + 'OrEqual') return false
  const first = Math.floor(values[lo]!) + (operators[lo] === left ? Number(!outside) : Number(outside))
  const last = Math.floor(values[hi]!) - (operators[hi] === right ? Number(!outside) : Number(outside))
  if (last < first || !parseTimelineDate(first, date1904) || !parseTimelineDate(last, date1904)) return false
  if (outside) {
    const original = operators[lo] === left && operators[hi] === right && values[lo]! <= values[hi]!
    model.timelineDateCondition = { operator: 'notBetween', expected: original ? [values[lo]!, values[hi]!] : [first, last], useWholeDay: true }
  } else {
    model.timelineDateRange = { startDate: first, endDate: last + 1, useWholeDay: true }
  }
  return true
}

// Native operands are serials or calendar dates, never locale-dependent
// text. Do not let a malformed comparison fall through to the UI selection.
function timelineOperand(value: unknown, date1904: boolean): number | undefined {
  if (typeof value === 'number') return parseTimelineDate(value, date1904)?.serial
  if (typeof value !== 'string') return undefined
  const iso = value.trim()
  if (!/^\d{4}-\d{2}-\d{2}(?:[Tt ]|$)/.test(iso)) return undefined
  return parseTimelineDate(iso, date1904)?.serial
}

// Both the TS and Rust filter engines operate on binary64 serials. Shift by one
// representable value when translating a strict edge into an inclusive one.
function adjacentSerial(value: number, direction: 1 | -1): number {
  if (value === 0) return direction * Number.MIN_VALUE
  const serial = new Float64Array([value]), bits = new BigUint64Array(serial.buffer)
  bits[0] = bits[0]! + ((value > 0) === (direction > 0) ? 1n : -1n)
  return serial[0]!
}

function preciseTimelinePair(model: SlicerCacheModel, outside: boolean, operators: unknown[], values: number[], date1904: boolean) {
  const lower = outside ? 'lessThan' : 'greaterThan', upper = outside ? 'greaterThan' : 'lessThan'
  const matches = (op: unknown, side: string) => op === side || op === side + 'OrEqual'
  const lo = matches(operators[0], lower) ? 0 : 1, hi = 1 - lo
  if (!matches(operators[lo], lower) || !matches(operators[hi], upper)) return false
  const first = (operators[lo] === lower) !== outside ? adjacentSerial(values[lo]!, 1) : values[lo]!
  const last = outside && operators[hi] !== upper ? adjacentSerial(values[hi]!, -1) : values[hi]!
  if (!parseTimelineDate(first, date1904) || !parseTimelineDate(last, date1904) || last < first) return false
  if (!outside && operators[hi] === upper) {
    if (first === last) return false
    model.timelineDateRange = { startDate: first, endDate: last, useWholeDay: false }
  } else {
    model.timelineDateCondition = { operator: outside ? 'notBetween' : 'between', expected: [first, last], useWholeDay: false }
  }
  return true
}

function bindTimelineState(model: SlicerCacheModel, state: Source, date1904: boolean, fieldIndex: number): boolean {
  if (state.field !== undefined && state.field !== fieldIndex
    || state.useWholeDay !== undefined && typeof state.useWholeDay !== 'boolean') return false
  const type = text(state.filterType)
  if (!type || type === 'unknown') return state.comparison === undefined
  const rule = timelineOperators.get(type)
  if (!rule) return false
  const [operator, lower, upper] = rule
  const selection = record(state.selection)
  let start = timelineOperand(selection.start, date1904), end = timelineOperand(selection.end, date1904)
  if (state.comparison !== undefined) {
    const comparison = record(state.comparison), operators = array(comparison.operators), raw = array(comparison.values)
    if (operators.length !== (upper ? 2 : 1) || raw.length !== operators.length) return false
    const values: number[] = []
    for (const operand of raw) {
      const value = timelineOperand(operand, date1904)
      if (value === undefined) return false
      values.push(value)
    }
    if (upper) {
      if (comparison.and !== (operator === 'between')) return false
      const pair = state.useWholeDay === true ? wholeDayComparison : preciseTimelinePair
      return pair(model, operator === 'notBetween', operators, values, date1904)
    }
    if (operators[0] !== lower) return false
    start = values[0]
  }
  if (start === undefined || (upper && (end === undefined || end < start))) return false
  const whole = state.useWholeDay === true
  if (operator === 'between' && end !== undefined && (whole || state.comparison === undefined && state.useWholeDay !== false)) {
    // Whole-day selections specify the last included calendar day.
    model.timelineDateRange = { startDate: Math.floor(start), endDate: Math.floor(end) + 1, useWholeDay: true }
  } else {
    model.timelineDateCondition = { operator, expected: upper ? [start, end!] : start, useWholeDay: whole }
  }
  return true
}

/** Native whole-day dateBetween also encodes a half-open selection. Only an
 * explicit author marker on the same report field can disambiguate them.
 * Never infer the editor from the ordinary Pivot dateFilter alone. */
function recoverTimelineAuthorState(model: SlicerCacheModel, reports: readonly PivotTableModel[], sourceId: string) {
  const range = model.timelineDateRange
  if (!range?.useWholeDay) return
  let authored: TimelineDateFilterState | undefined
  for (const report of reports) {
    const field = findSlicerReportField(report, sourceId)
    if (!field || !report.fields.some(item => item.area !== 'value' && item.sourceFieldId === sourceId
      && (item.timelineDateRange !== undefined || item.timelineDateCondition !== undefined))) return
    let state: TimelineDateFilterState
    try { state = readTimelineReportFilterState(report, field.id) }
    catch (error) {
      if (error instanceof RangeError || error instanceof TypeError) return
      throw error
    }
    if (authored && !equivalentModelData(state, authored)) return
    authored = state
  }
  if (authored?.range?.useWholeDay) {
    const bounds = effectiveTimelineDateRange(authored.range)
    if (bounds.startDate === range.startDate && bounds.endDate === range.endDate) model.timelineDateRange = authored.range
  } else if (authored?.condition?.useWholeDay && authored.condition.operator === 'between') {
    const operands = authored.condition.expected
    if (!Array.isArray(operands) || Math.floor(operands[0]) !== range.startDate || Math.floor(operands[1]) + 1 !== range.endDate) return
    delete model.timelineDateRange
    model.timelineDateCondition = authored.condition
  }
}

function bindCache(workbook: WorkbookModel, unitId: string, raw: Source, sheetNames: Source): SlicerCacheModel | undefined {
  if (raw.unsupportedFilter === true) return undefined
  const kind = raw.kind, part = text(raw.partPath), name = text(raw.name), sourceName = text(raw.sourceName)
  if ((kind !== 'timeline' && kind !== 'slicer') || !part || !name || !sourceName) return undefined
  const id = 'office-slicer-cache:' + part, options = cacheOptions(raw.settings)
  const properties: Omit<SlicerCacheModel, 'source'> = { id, name, sourceName, unitId, type: kind, revision: 0,
    ...(Object.keys(options).length ? { options } : {}) }
  if (raw.table !== undefined) {
    const source = record(raw.table)
    const tableId = integer(source.officeTableId, 1), columnId = integer(source.column, 1)
    if (tableId === undefined || columnId === undefined) return undefined
    const table = only(workbook.tables?.filter(table => table.officeTableId === tableId))
    const column = only(table?.columns.filter(column => column.officeColumnId === columnId))
    if (!table || !column || column.name !== sourceName || kind !== 'slicer') return undefined
    return { ...properties, source: { kind: 'table', subUnitId: table.sheetId, tableId: table.id, columnId: column.id } }
  }
  const reports = boundPivotReports(workbook, raw, sheetNames), first = reports[0]
  if (!first || reports.length !== array(raw.reports).length) return undefined
  const staged = stageReports(workbook, reports)
  if (!staged) return undefined
  const { cache } = staged
  const index = integer(raw.fieldIndex, 0, MAX_EXCEL_COLS - 1)
  if (raw.fieldIndex !== undefined && index === undefined) return undefined
  const field = only(cache.fields?.filter(field => field.name === sourceName
    && (index === undefined || field.sourceColumn === first.source.range.startCol + index)))
  if (!field) return undefined
  // Native controls filter cache fields even when no row/column/page axis uses
  // them (ONLYOFFICE sdkjs cell/model/Slicer.js, applyPivotFilter). Keep a hidden
  // report instance so the existing filter/compute/history pipeline can own it.
  for (const report of staged.copies) {
    if (findSlicerReportField(report, field.id)) continue
    const ids = new Set(report.fields.map(item => item.id))
    let id = field.id, suffix = 0
    while (ids.has(id)) id = `native-slicer-field:${field.id}:${++suffix}`
    report.fields.push({ id, sourceFieldId: field.id, sourceColumn: field.sourceColumn,
      name: sourceName, area: 'hidden', position: report.fields.filter(item => item.area === 'hidden').length })
  }
  const model: SlicerCacheModel = { ...properties,
    source: { kind: 'pivot', pivotCacheId: cache.id, sourceFieldId: field.id },
    connections: { pivotTables: reports.map(report => ({ subUnitId: report.anchor.subUnitId, pivotTableId: report.id })) } }
  if (kind === 'timeline') {
    if (!bindTimelineState(model, record(raw.timelineState), workbook.date1904, field.sourceColumn - first.source.range.startCol)) return undefined
    recoverTimelineAuthorState(model, staged.copies, field.id)
  } else {
    const members = array(raw.memberStates).map(record)
    const indices = new Set<number>(), identities = new Map<string, boolean>()
    const selected: RecordValue[] = []
    const filtered = members.some(member => member.selected === false)
    for (const member of members) {
      const index = integer(member.index)
      if (index === undefined || indices.has(index) || typeof member.selected !== 'boolean') return undefined
      indices.add(index)
      if (!filtered) continue
      const value = memberValue(member.value, workbook.date1904)
      if (!value) {
        // An absent, deselected cache member does not contribute to an include list.
        if (member.selected) return undefined
        continue
      }
      const key = getRecordValueKey(value)
      const previous = identities.get(key)
      if (previous !== undefined && previous !== member.selected) return undefined
      if (previous === undefined && member.selected) selected.push(value)
      identities.set(key, member.selected)
    }
    if (filtered) model.recordSelection = { mode: 'include', values: selected }
  }
  staged.commit()
  return model
}

// Chart IDs are rebound later. Only detach the specific native views which
// failed to materialize. Leave all unrelated structural validation to the host.
function detachUnboundViews(workbook: WorkbookModel, failed: Map<string, Set<string>>): void {
  const originals: Array<{ sheetId: string; state: SheetDrawingState }> = []
  for (const sheet of workbook.sheets) {
    const ids = failed.get(sheet.id), state = sheet.drawingState
    if (!ids?.size || !state) continue
    const empty = new Set<string>(), parents = new Map<string, string[]>(), counts = new Map<string, number>()
    const bound = (ref: SheetDrawingRef) => (ref.kind !== 'slicer' && ref.kind !== 'timeline') || !ids.has(ref.kind + ':' + ref.id)
    const groups = state.groups.map(group => {
      const members = group.members.filter(bound)
      counts.set(group.id, members.length)
      if (!members.length && group.members.length) empty.add(group.id)
      for (const ref of members) if (ref.kind === 'group') {
        const list = parents.get(ref.id) ?? []
        list.push(group.id); parents.set(ref.id, list)
      }
      return { ...group, members }
    })
    // Set iteration also visits ancestors added by an earlier child.
    for (const id of empty) for (const parent of parents.get(id) ?? []) {
      const count = counts.get(parent)! - 1
      counts.set(parent, count)
      if (!count) empty.add(parent)
    }
    const retained = (ref: SheetDrawingRef) => ref.kind !== 'group' || !empty.has(ref.id)
    const rootOrder = state.rootOrder.filter(ref => bound(ref) && retained(ref))
    if (rootOrder.length === state.rootOrder.length && groups.every((g, i) => g.members.length === state.groups[i]!.members.length)) continue
    originals.push({ sheetId: sheet.id, state })
    sheet.drawingState = { ...state, rootOrder, groups: groups.filter(g => !empty.has(g.id)).map(g => ({ ...g, members: g.members.filter(retained) })) }
  }
  if (originals.length) workbook.metadata!.nativeSlicerUnboundDrawingStates = originals
}

/** Bind native resource names and numeric IDs once to the canonical workbook model. */
export function importNativeSlicerControls(workbook: WorkbookModel, value: unknown): void {
  const unitId = workbook.id
  if (value === undefined || !unitId) return
  const native = record(value), sheetNames = record(native.sheets), caches = new Map<string, SlicerCacheModel>()
  const diagnostics: string[] = []
  if (array(native.detachedExtensions).length) diagnostics.push('Office 控件缺少有效关联，已保留原始扩展。')
  for (const [owner, item] of Object.entries(record(native.drawingDependencies))) {
    const graph = record(item)
    if (array(graph.missingIds).length || array(graph.missingContentTypes).length || Object.keys(record(graph.missingTargets)).length) {
      diagnostics.push('Office 控件绘图缺少关系、资源或类型，已保留可读取的原始内容 ' + owner)
    }
  }
  for (const part of array(native.parts).map(record)) {
    if (part.detached === true) diagnostics.push('Office 控件引用失效，已单独保留未绑定部件 ' + text(part.path))
    const missing = text(part.missingTarget)
    if (missing) diagnostics.push('Office 控件缺少内部部件，已保留原始关系 ' + missing)
  }
  workbook.metadata ??= {}
  // The same OPC source follows snapshots for preserving unprojected elements in later writeout.
  workbook.metadata.nativeSlicers = native
  const defaultSlicerStyle = styleName('slicer', native.defaultSlicerStyle)
  const defaultTimelineStyle = styleName('timeline', native.defaultTimelineStyle)
  if (defaultSlicerStyle && !workbook.slicerStyles) workbook.slicerStyles = { defaultSlicerStyle, styles: [] }
  if (defaultTimelineStyle && !workbook.timelineStyles) workbook.timelineStyles = { defaultTimelineStyle, styles: [] }
  const cacheUids = new Map<string, string>()
  const sources = new Map<string, Source>(), conflicts = new Set<string>(), parts = new Set<string>()
  for (const item of array(native.caches).map(record)) {
    const part = text(item.partPath)
    const identity = JSON.stringify([item.kind, text(item.name).toLowerCase()])
    const uid = text(item.uid).toLowerCase()
    if (/^\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/.test(uid)) {
      const previous = cacheUids.get(uid)
      if (previous !== undefined) { conflicts.add(previous); conflicts.add(identity) }
      cacheUids.set(uid, identity)
    }
    if (parts.has(part)) conflicts.add(part)
    if (sources.has(identity)) conflicts.add(identity)
    parts.add(part); sources.set(identity, item)
  }
  const eligible = new Map<string, Source>()
  for (const [identity, item] of sources) {
    const part = text(item.partPath)
    if (conflicts.has(identity) || conflicts.has(part)) {
      diagnostics.push('Office 控件缓存标识重复 ' + part); continue
    }
    eligible.set(JSON.stringify([item.kind, item.name]), item)
  }
  // One anchor can contain several controls. The parser emits its children
  // in paint order, while the view parts are grouped by relationship type.
  const drawings = new Map<string, { drawing: Source; ordinal: number } | null>()
  for (const [ordinal, drawing] of array(native.drawings).map(record).entries()) {
    const key = JSON.stringify([drawing.officeSheetId, drawing.kind, drawing.name])
    drawings.set(key, drawings.has(key) ? null : { drawing, ordinal })
  }
  const bound = new Set<Source>()
  const views: SlicerModel[] = []
  const layers = new Map<string, Array<{ slot: number; order: number; ordinal: number; view: SlicerModel }>>()
  const failed = new Map<string, Set<string>>(), seen = new Set<string>(), duplicates = new Set<string>()
  const candidates = array(native.views).map(record).map(item => {
    const name = text(item.name), sheet = only(workbook.sheets.filter(sheet => sheet.name === item.sheetName))
    const key = JSON.stringify([item.officeSheetId, item.kind, name])
    const id = 'office-slicer:' + (text(item.uid) || key)
    const uidKey = /^office-slicer:\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/i.test(id) ? id.toLowerCase() : id
    for (const identity of [uidKey, key]) {
      if (seen.has(identity)) duplicates.add(identity)
      seen.add(identity)
    }
    return { item, name, sheet, key, id, uidKey }
  })
  for (const { item, name, sheet, key, id, uidKey } of candidates) {
    if (sheet) {
      const ids = failed.get(sheet.id) ?? new Set<string>()
      ids.add(item.kind + ':' + id); failed.set(sheet.id, ids)
    }
    if (duplicates.has(uidKey) || duplicates.has(key) || id.length > 1024 || /[\u0000-\u001f]/.test(id)) {
      diagnostics.push('Office 控件标识无效或重复 ' + name); continue
    }
    const cacheKey = JSON.stringify([item.kind, item.cacheName]), raw = eligible.get(cacheKey)
    const match = drawings.get(JSON.stringify([item.officeSheetId, item.kind, item.name]))
    if (match === null) { diagnostics.push('Office 控件存在多个同名绘图，无法确定锚点 ' + text(item.name)); continue }
    const drawing = match?.drawing
    const officeId = integer(item.officeSheetId, 1)
    if (!raw || !drawing || !sheet || !name || officeId === undefined || sheetNames[officeId] !== sheet.name
      || (item.kind !== 'slicer' && item.kind !== 'timeline')) {
      diagnostics.push('未能绑定 Office 控件 ' + name); continue
    }
    const view: SlicerModel = { id, unitId, hostSheetId: sheet.id, type: item.kind, name, cacheId: '', sourceFieldId: '',
      position: { row: 0, column: 0 }, size: { rows: 1, columns: 1 }, revision: 0 }
    if (typeof drawing.description === 'string') view.description = drawing.description
    if (typeof drawing.visible === 'boolean') view.visible = drawing.visible
    if (typeof drawing.selectable === 'boolean') view.selectable = drawing.selectable
    if (!setViewGeometry(workbook, view, drawing)) { diagnostics.push('Office 控件绘图边界无效 ' + name); continue }
    const cache = caches.get(cacheKey) ?? bindCache(workbook, unitId, raw, sheetNames)
    if (!cache) { diagnostics.push('未能绑定 Office 控件缓存 ' + text(raw.partPath)); continue }
    caches.set(cacheKey, cache)
    view.cacheId = cache.id
    const source = cache.source
    view.sourceFieldId = source.kind === 'table' ? source.columnId : source.sourceFieldId
    if (source.kind === 'table') view.tableId = source.tableId
    else view.pivotTableId = cache.connections?.pivotTables[0]?.pivotTableId
    setViewProperties(view, item, workbook.date1904)
    const order = integer(drawing.order)
    if (match && order !== undefined && !sheet.drawingState) {
      const list = layers.get(sheet.id) ?? []
      list.push({ slot: views.length, order, ordinal: match.ordinal, view })
      layers.set(sheet.id, list)
    }
    failed.get(sheet.id)!.delete(view.type + ':' + id)
    bound.add(item); bound.add(raw); bound.add(drawing)
    views.push(view)
  }
  // Preserve unranked legacy views, sheet boundaries and explicit groups.
  for (const list of layers.values()) {
    const ranked = [...list].sort((a, b) => a.order - b.order || a.ordinal - b.ordinal)
    list.forEach(({ slot }, index) => { views[slot] = ranked[index]!.view })
  }
  if (views.length) {
    workbook.slicers = views
    workbook.slicerCaches = [...eligible.keys()].flatMap(key => caches.get(key) ?? [])
  }
  detachUnboundViews(workbook, failed)
  const unbound = unboundSlicerFragments(native, bound)
  if (unbound) workbook.metadata.nativeSlicerUnbound = unbound
  else delete workbook.metadata.nativeSlicerUnbound
  if (diagnostics.length) workbook.metadata.nativeSlicerDiagnostics = diagnostics
}
