import { drawingAffineBounds, drawingAffineFromFrame, normalizeDrawingAffineGeometry } from '../domain/drawing-affine.ts'
import type { PivotTableModel, SheetSlicerCacheOptions, SlicerCacheModel, SlicerModel, SlicerType, TimelineLevel, WorkbookModel } from '../domain/model.ts'
import type { RecordValue } from '../domain/record-value.ts'
import { captureSlicerDrawing } from '../features/slicer/slicer-drawing.ts'
import { ensurePivotCache, findSlicerReportField } from '../features/slicer/slicer-connections.ts'
import { parseTimelineDate } from '../features/slicer/timeline-date.ts'
import { sheetClipboardObjectAxes } from '../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../rendering/spreadsheet/layout.ts'
import { array, record, text } from './validation.ts'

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
  const axes = sheetClipboardObjectAxes(workbook, sheet)
  const markerX = from ? axes.columns.offset(from.column) + from.offsetX : undefined
  const markerY = from ? axes.rows.offset(from.row) + from.offsetY : undefined
  const nativeX = integer(frame.x, -Number.MAX_SAFE_INTEGER), nativeY = integer(frame.y, -Number.MAX_SAFE_INTEGER)
  const frameX = nativeX === undefined ? undefined : nativeX / EMU_PER_CSS_PIXEL
  const frameY = nativeY === undefined ? undefined : nativeY / EMU_PER_CSS_PIXEL
  const anchorType = native.anchorType === 'none' || native.anchorType === 'position' ? native.anchorType : 'both'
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
  if (native.drawingGeometry !== undefined) {
    try { view.drawingGeometry = normalizeDrawingAffineGeometry(native.drawingGeometry) }
    catch { return false }
  } else if (rotation || frame.flipH === true || frame.flipV === true) {
    const geometry = drawingAffineFromFrame({ left, top, width, height }, rotation)
    const basis = geometry.matrix
    if (frame.flipH === true) { basis.e += basis.a * width; basis.f += basis.b * width; basis.a *= -1; basis.b *= -1 }
    if (frame.flipV === true) { basis.e += basis.c * height; basis.f += basis.d * height; basis.c *= -1; basis.d *= -1 }
    view.drawingGeometry = geometry
  }
  const bounds = view.drawingGeometry ? drawingAffineBounds(view.drawingGeometry) : { left, top, width, height }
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

function boundPivotReports(workbook: WorkbookModel, raw: Source, sheetNames: Source): PivotTableModel[] {
  const path = text(raw.pivotCachePath), references = array(raw.reports).map(record)
  return references.flatMap(reference => {
    const id = integer(reference.officeSheetId, 1)
    const sheet = id === undefined ? undefined : workbook.sheets.find(sheet => sheet.name === sheetNames[id])
    if (!sheet) return []
    const pivot = workbook.pivotTables?.find(report => report.anchor.subUnitId === sheet.id && report.name === reference.name
      && (!path || report.pivotCacheId === 'office-pivot-cache:' + path))
    return pivot ? [pivot] : []
  })
}

function bindCache(workbook: WorkbookModel, unitId: string, raw: Source, sheetNames: Source): SlicerCacheModel | undefined {
  const kind = raw.kind, part = text(raw.partPath), name = text(raw.name), sourceName = text(raw.sourceName)
  if ((kind !== 'timeline' && kind !== 'slicer') || !part || !name || !sourceName) return undefined
  const id = 'office-slicer-cache:' + part, options = cacheOptions(raw.settings)
  const properties: Omit<SlicerCacheModel, 'source'> = { id, name, sourceName, unitId, type: kind, revision: 0,
    ...(Object.keys(options).length ? { options } : {}) }
  if (raw.table !== undefined) {
    const source = record(raw.table)
    const table = workbook.tables?.find(table => table.officeTableId === source.officeTableId)
    const column = table?.columns.find(column => column.officeColumnId === source.column)
    if (!table || !column || column.name !== sourceName || kind !== 'slicer') return undefined
    return { ...properties, source: { kind: 'table', subUnitId: table.sheetId, tableId: table.id, columnId: column.id } }
  }
  const reports = boundPivotReports(workbook, raw, sheetNames), first = reports[0]
  if (!first || reports.length !== array(raw.reports).length) return undefined
  const cache = ensurePivotCache(workbook, first)
  const index = integer(raw.fieldIndex, 0, MAX_EXCEL_COLS - 1)
  const field = cache.fields?.find(field => field.name === sourceName
    && (index === undefined || field.sourceColumn === first.source.range.startCol + index))
  if (!field || reports.some(report => report.pivotCacheId !== cache.id)) return undefined
  // Native controls filter cache fields even when no row/column/page axis uses
  // them (ONLYOFFICE sdkjs cell/model/Slicer.js, applyPivotFilter). Keep a hidden
  // report instance so the existing filter/compute/history pipeline can own it.
  for (const report of reports) {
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
    const state = record(raw.timelineState), selection = record(state.selection)
    const start = typeof selection.start === 'string' ? parseTimelineDate(selection.start, workbook.date1904)?.serial : undefined
    const end = typeof selection.end === 'string' ? parseTimelineDate(selection.end, workbook.date1904)?.serial : undefined
    if (state.filterType === 'dateBetween' && start !== undefined && end !== undefined && end >= start) {
      if (state.useWholeDay === false) model.timelineDateCondition = { operator: 'between', expected: [start, end], useWholeDay: false }
      else model.timelineDateRange = { startDate: Math.floor(start), endDate: Math.floor(end) + 1, useWholeDay: true }
    }
  } else {
    const members = array(raw.memberStates).map(record)
    if (members.length && members.every(member => typeof member.selected === 'boolean') && members.some(member => member.selected === false)) {
      const selected = members.filter(member => member.selected === true).map(member => memberValue(member.value, workbook.date1904))
      if (selected.every(value => value !== undefined)) model.recordSelection = { mode: 'include', values: selected }
    }
  }
  return model
}

/** Bind native resource names and numeric IDs once to the canonical workbook model. */
export function importNativeSlicerControls(workbook: WorkbookModel, value: unknown): void {
  const unitId = workbook.id
  if (value === undefined || !unitId) return
  const native = record(value), sheetNames = record(native.sheets), caches = new Map<string, SlicerCacheModel>()
  const diagnostics: string[] = []
  workbook.metadata ??= {}
  // The same OPC source follows snapshots for preserving unprojected elements in later writeout.
  workbook.metadata.nativeSlicers = native
  const defaultSlicerStyle = styleName('slicer', native.defaultSlicerStyle)
  const defaultTimelineStyle = styleName('timeline', native.defaultTimelineStyle)
  if (defaultSlicerStyle && !workbook.slicerStyles) workbook.slicerStyles = { defaultSlicerStyle, styles: [] }
  if (defaultTimelineStyle && !workbook.timelineStyles) workbook.timelineStyles = { defaultTimelineStyle, styles: [] }
  for (const item of array(native.caches).map(record)) {
    const cache = bindCache(workbook, unitId, item, sheetNames)
    const key = JSON.stringify([item.kind, item.name])
    if (!cache || caches.has(key)) { diagnostics.push('未能绑定 Office 控件缓存 ' + text(item.partPath)); continue }
    caches.set(key, cache)
  }
  const drawings = new Map(array(native.drawings).map(record).map(value =>
    [JSON.stringify([value.officeSheetId, value.kind, value.name]), value] as const))
  const views: SlicerModel[] = []
  for (const item of array(native.views).map(record)) {
    const cache = caches.get(JSON.stringify([item.kind, item.cacheName]))
    const drawing = drawings.get(JSON.stringify([item.officeSheetId, item.kind, item.name]))
    const sheet = workbook.sheets.find(sheet => sheet.name === item.sheetName)
    const name = text(item.name)
    if (!cache || !drawing || !sheet || !name) { diagnostics.push('未能绑定 Office 控件 ' + name); continue }
    const source = cache.source
    const view: SlicerModel = { id: 'office-slicer:' + text(item.uid, JSON.stringify([item.officeSheetId, item.kind, name])),
      unitId, hostSheetId: sheet.id, type: cache.type, name, cacheId: cache.id,
      sourceFieldId: source.kind === 'table' ? source.columnId : source.sourceFieldId,
      ...(source.kind === 'table' ? { tableId: source.tableId } : { pivotTableId: cache.connections?.pivotTables[0]?.pivotTableId }),
      position: { row: 0, column: 0 }, size: { rows: 1, columns: 1 }, revision: 0 }
    if (typeof drawing.description === 'string') view.description = drawing.description
    if (typeof drawing.visible === 'boolean') view.visible = drawing.visible
    if (typeof drawing.selectable === 'boolean') view.selectable = drawing.selectable
    if (!setViewGeometry(workbook, view, drawing)) { diagnostics.push('Office 控件绘图边界无效 ' + name); continue }
    setViewProperties(view, item, workbook.date1904)
    views.push(view)
  }
  if (views.length) {
    workbook.slicers = views
    workbook.slicerCaches = [...caches.values()]
  }
  if (diagnostics.length) workbook.metadata.nativeSlicerDiagnostics = diagnostics
}
