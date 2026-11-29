import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import type { SheetPrintAxisRange, SheetPrintLayoutConfig, SheetPrintRenderConfig, SheetPrintSelection, SheetPrintSettings, SheetPrintSheetSettings } from '../../domain/sheet-print.ts'
import type { RenderRect } from '../../rendering/contracts.ts'
import { toExcelWorkbookView, type ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { AxisIndex, GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH, SpreadsheetGeometry, type SpreadsheetRenderSheet } from '../../rendering/spreadsheet/layout.ts'
import { drawingAffineBounds } from '../../domain/drawing-affine.ts'
import { chartDrawingWorldBounds } from '../charts/chart-drawing-affine.ts'
import { sheetImageGeometryRange } from '../sheet-images/sheet-image-layout.ts'
import { normalizeSheetPrintSettings, normalizeSheetPrintLayout, normalizeSheetPrintRender, normalizeSheetPrintRange, sheetPrintMargins, sheetPrintPageSize, SheetPrintError } from './sheet-print-model.ts'

export interface SheetPrintTaskOptions {
  signal?: AbortSignal; current?: () => boolean; maxPages?: number; maxWorkingBytes?: number
  onProgress?(stage: 'layout' | 'media' | 'render', completed: number, total: number): void
}
export interface SheetPrintAxisSlice { start: number; end: number; offset: number; length: number }
export interface SheetPrintFragment { range: CellRange; sourceX: number; sourceY: number; rect: RenderRect; repeatRow: boolean; repeatColumn: boolean }
export interface SheetPrintPage {
  id: string; sheetId: string; sheetName: string; areaIndex: number; number: number; total: number; sheetNumber: number; sheetTotal: number
  size: { w: number; h: number }; margin: { top: number; right: number; bottom: number; left: number }; scale: number
  layout: SheetPrintLayoutConfig; render: SheetPrintRenderConfig; fragments: SheetPrintFragment[]
}
export interface SheetPrintSheetPlan { sheet: SpreadsheetRenderSheet; geometry: SpreadsheetGeometry; ranges: CellRange[] }
export interface SheetPrintPlan { pages: SheetPrintPage[]; sheets: Map<string, SheetPrintSheetPlan>; sourceSheets: readonly ExcelSheetView[]; settings: SheetPrintSettings; targets: Array<{ sheetId: string; range: CellRange }> }
export function assertSheetPrintTask(options: SheetPrintTaskOptions): void {
  if (options.signal?.aborted) throw new DOMException('打印已取消。', 'AbortError')
  if (options.current && !options.current()) throw new SheetPrintError('SHEET_PRINT_STALE', '打印来源、权限或宿主已经改变。')
}
export async function yieldSheetPrint(options: SheetPrintTaskOptions): Promise<void> {
  assertSheetPrintTask(options); await new Promise<void>(resolve => setTimeout(resolve, 0)); assertSheetPrintTask(options)
}
export function waitSheetPrint<T>(promise: Promise<T>, options: SheetPrintTaskOptions): Promise<T> {
  assertSheetPrintTask(options)
  return new Promise<T>((resolve, reject) => {
    const cleanup = () => options.signal?.removeEventListener('abort', abort), abort = () => { cleanup(); reject(new DOMException('打印准备已取消。', 'AbortError')) }
    options.signal?.addEventListener('abort', abort, { once: true })
    promise.then(value => { cleanup(); try { assertSheetPrintTask(options); resolve(value) } catch (error) { reject(error) } }, error => { cleanup(); reject(error) })
    if (options.signal?.aborted) abort()
  })
}
const width = (axis: AxisIndex, range?: SheetPrintAxisRange): number => range ? axis.offset(range.end + 1) - axis.offset(range.start) : 0
function segments(range: SheetPrintAxisRange, repeat?: SheetPrintAxisRange): SheetPrintAxisRange[] {
  if (!repeat || range.end < repeat.start || range.start > repeat.end) return [range]
  return [range.start < repeat.start ? { start: range.start, end: repeat.start - 1 } : undefined,
    range.end > repeat.end ? { start: repeat.end + 1, end: range.end } : undefined].filter((item): item is SheetPrintAxisRange => !!item)
}
/** Axis pagination queries sparse prefix sums; oversized single rows/columns
 * produce successive clipped slices instead of losing their trailing content. */
export function paginateSheetPrintAxis(axis: AxisIndex, ranges: readonly SheetPrintAxisRange[], capacity: number, maxCount: number | null, manualBreaks: readonly number[] = [], maxPages = 10000): SheetPrintAxisSlice[][] {
  if (!Number.isFinite(capacity) || capacity <= 0) throw new SheetPrintError('SHEET_PRINT_PAGE_SIZE', '重复标题与页边距没有留下正文空间。')
  const result: SheetPrintAxisSlice[][] = [], stops = [...manualBreaks].sort((a, b) => a - b)
  let current: SheetPrintAxisSlice[] = [], used = 0, count = 0
  const flush = () => { if (current.length) { result.push(current); current = []; used = 0; count = 0; if (result.length > maxPages) throw new SheetPrintError('SHEET_PRINT_LIMIT', '分页数量超过任务预算。') } }
  for (const range of ranges) {
    let start = range.start
    while (start <= range.end) {
      const visible = axis.nextVisible(start, 1); if (visible === undefined || visible > range.end) break
      start = visible
      if (stops.includes(start)) flush()
      const size = axis.size(start)
      if (size > capacity + 1e-7) {
        flush()
        for (let offset = 0; offset < size; offset += capacity) { current.push({ start, end: start, offset, length: Math.min(capacity, size - offset) }); flush() }
        start++; continue
      }
      if (size > capacity - used + 1e-7 || maxCount !== null && count >= maxCount) { flush(); continue }
      const base = axis.offset(start), available = capacity - used
      let end = Math.min(range.end, axis.locate(base + available), maxCount === null ? range.end : start + maxCount - count - 1)
      const stop = stops.find(stop => stop > start && stop <= end); if (stop !== undefined) end = stop - 1
      while (end > start && axis.offset(end + 1) - base > available + 1e-7) end--
      const length = axis.offset(end + 1) - base
      current.push({ start, end, offset: 0, length }); used += length; count += end - start + 1; start = end + 1
      if (used >= capacity - 1e-7 || maxCount !== null && count >= maxCount || stop !== undefined) flush()
    }
  }
  flush(); return result
}
function printSheet(source: ExcelSheetView, render: SheetPrintRenderConfig): SpreadsheetRenderSheet {
  return { ...source, freeze: { rows: 0, columns: 0 }, outline: undefined, backgroundImage: undefined, tableFilterHeaders: [], showGridlines: render.gridlines,
    ...(render.includeHiddenRows ? { hiddenRows: [], filteredRows: [], rowHiddenSpans: [], outlineHiddenRows: [], outlineHiddenRowSpans: [],
      rowHeights: Object.fromEntries(Object.entries(source.rowHeights ?? {}).map(([key, value]) => [key, value > 0 ? value : source.defaultRowHeight || 26])),
      rowAutoHeights: Object.fromEntries(Object.entries(source.rowAutoHeights ?? {}).map(([key, value]) => [key, value > 0 ? value : source.defaultRowHeight || 26])),
      rowHeightSpans: source.rowHeightSpans?.map(span => ({ ...span, value: span.value > 0 ? span.value : source.defaultRowHeight || 26 })), defaultRowHeight: source.defaultRowHeight || 26 }
      : {}),
    ...(render.includeHiddenColumns ? { hiddenColumns: [], columnHiddenSpans: [], outlineHiddenColumns: [], outlineHiddenColumnSpans: [],
      columnWidths: Object.fromEntries(Object.entries(source.columnWidths ?? {}).map(([key, value]) => [key, value > 0 ? value : source.defaultColumnWidth || 112])),
      columnWidthSpans: source.columnWidthSpans?.map(span => ({ ...span, value: span.value > 0 ? span.value : source.defaultColumnWidth || 112 })), defaultColumnWidth: source.defaultColumnWidth || 112 }
      : {}),
  }
}
function usedRange(workbook: WorkbookModel, sheet: SpreadsheetRenderSheet, geometry: SpreadsheetGeometry): CellRange {
  let endRow = 0, endCol = 0
  for (const address of Object.keys(sheet.cells)) {
    const match = /^([A-Z]+)([1-9]\d*)$/i.exec(address); if (!match) continue
    let col = 0; for (const char of match[1]!.toUpperCase()) col = col * 26 + char.charCodeAt(0) - 64
    endRow = Math.max(endRow, Number(match[2]) - 1); endCol = Math.max(endCol, col - 1)
  }
  for (const merge of geometry.merges) { endRow = Math.max(endRow, merge.endRow); endCol = Math.max(endCol, merge.endColumn) }
  for (const image of sheet.images ?? []) { const range = sheetImageGeometryRange(geometry, image); endRow = Math.max(endRow, range.endRow); endCol = Math.max(endCol, range.endCol) }
  const addBounds = (bounds: { left: number; top: number; width: number; height: number }) => {
    endRow = Math.max(endRow, geometry.rows.locate(Math.max(0, bounds.top + bounds.height - 1e-7)))
    endCol = Math.max(endCol, geometry.columns.locate(Math.max(0, bounds.left + bounds.width - 1e-7)))
  }
  for (const chart of workbook.charts ?? []) if (chart.sheetId === sheet.id) { const bounds = chartDrawingWorldBounds(chart); addBounds({ ...bounds, left: bounds.left - GRID_HEADER_WIDTH, top: bounds.top - GRID_HEADER_HEIGHT }) }
  for (const shape of workbook.sheets.find(item => item.id === sheet.id)?.shapes ?? []) addBounds(drawingAffineBounds(shape.geometry))
  for (const slicer of workbook.slicers ?? []) if (slicer.hostSheetId === sheet.id) {
    if (slicer.drawingGeometry) addBounds(drawingAffineBounds(slicer.drawingGeometry))
    else if (slicer.layout) addBounds(slicer.layout)
    else { endRow = Math.max(endRow, slicer.position.row + slicer.size.rows - 1); endCol = Math.max(endCol, slicer.position.column + slicer.size.columns - 1) }
  }
  return { startRow: 0, startCol: 0, endRow: Math.min(1048575, endRow), endCol: Math.min(16383, endCol) }
}
function repeatBand(config: SheetPrintSheetSettings | undefined, sheet: ExcelSheetView, axis: 'row' | 'column', layout: SheetPrintLayoutConfig): SheetPrintAxisRange | undefined {
  const explicit = axis === 'row' ? config?.repeatRows : config?.repeatColumns
  if (explicit) return explicit
  const count = axis === 'row' ? sheet.freeze?.rows : sheet.freeze?.columns
  return count && layout.freeze.includes(axis === 'row' ? 'Row' : 'Column') ? { start: 0, end: count - 1 } : undefined
}
export async function planSheetPrint(workbook: WorkbookModel, input: SheetPrintSettings, context: SheetPrintTaskOptions & { activeSheetId?: string; selections?: readonly SheetPrintSelection[] } = {}): Promise<SheetPrintPlan> {
  assertSheetPrintTask(context)
  const settings = normalizeSheetPrintSettings(input), view = toExcelWorkbookView(workbook), sheets = new Map<string, SheetPrintSheetPlan>(), pages: SheetPrintPage[] = [], targets: SheetPrintPlan['targets'] = []
  const maxPages = context.maxPages ?? 10000
  if (!Number.isSafeInteger(maxPages) || maxPages < 1 || maxPages > 100000) throw new SheetPrintError('SHEET_PRINT_LIMIT', '分页预算无效。')
  const activeId = context.activeSheetId ?? workbook.activeSheetId ?? workbook.sheets[0]?.id
  const requested: Array<{ id: string; range?: CellRange }> = []
  if (settings.layout.area === 'CurrentSelection' || settings.layout.area === 'AllSelection') {
    for (const selection of context.selections ?? []) if (settings.layout.area === 'AllSelection' || selection.sheetId === activeId) {
      for (const range of selection.ranges) requested.push({ id: selection.sheetId, range: normalizeSheetPrintRange(range) })
    }
    if (!requested.length) throw new SheetPrintError('SHEET_PRINT_SELECTION', '没有可打印的选区。')
  } else if (settings.layout.area === 'CurrentSheet') { if (activeId) requested.push({ id: activeId }) }
  else if (settings.layout.subUnitIds.length) for (const target of settings.layout.subUnitIds) requested.push(typeof target === 'string' ? { id: target } : target)
  else for (const sheet of view.sheets) if (sheet.visible !== false) requested.push({ id: sheet.id })
  let processed = 0
  for (const [areaIndex, target] of requested.entries()) {
    assertSheetPrintTask(context)
    const source = view.sheets.find(sheet => sheet.id === target.id)
    if (!source) throw new SheetPrintError('SHEET_PRINT_SOURCE', '打印目标工作表已关闭。')
    const local = settings.sheets?.[source.id], layout = normalizeSheetPrintLayout({ ...settings.layout, ...local?.layout }), render = normalizeSheetPrintRender({ ...settings.render, ...local?.render })
    const titleRows = repeatBand(local, source, 'row', layout), titleColumns = repeatBand(local, source, 'column', layout)
    // Sparse axes cover the Office grid without allocating a row per index.
    // An explicit blank range or an absolute drawing may exceed used cells.
    const previous = sheets.get(source.id), printable: SpreadsheetRenderSheet = previous?.sheet ?? { ...printSheet(source, render), rowCount: 1048576, columnCount: 16384 },
      axes = previous?.geometry ?? new SpreadsheetGeometry(printable)
    const ranges = target.range ? [target.range] : local?.printAreas !== undefined ? local.printAreas : [usedRange(workbook, printable, axes)]
    if (!ranges.length) throw new SheetPrintError('SHEET_PRINT_EMPTY_AREA', '此工作表的打印区域已为空，请重新设置打印区域或清除区域设置。')
    sheets.set(source.id, { sheet: printable, geometry: axes, ranges: [...previous?.ranges ?? [], ...ranges] })
    for (const [rangeIndex, range] of ranges.entries()) {
      const rowRange = { start: range.startRow, end: range.endRow }, colRange = { start: range.startCol, end: range.endCol },
        rows = segments(rowRange, titleRows), columns = segments(colRange, titleColumns), titleHeight = width(axes.rows, titleRows), titleWidth = width(axes.columns, titleColumns),
        dataHeight = rows.reduce((sum, item) => sum + width(axes.rows, item), 0), dataWidth = columns.reduce((sum, item) => sum + width(axes.columns, item), 0),
        size = sheetPrintPageSize(layout), margin = sheetPrintMargins(layout)
      const anyHeader = render.isCustomHeaderFooter ? Object.values(render.headerFooterSetting).some(Boolean) : render.headerFooter.length > 0
      if (anyHeader) { margin.top = Math.max(margin.top, 24); margin.bottom = Math.max(margin.bottom, 24) }
      const headingWidth = render.rowColumnHeadings ? 40 : 0, headingHeight = render.rowColumnHeadings ? 22 : 0,
        availableWidth = size.w - margin.left - margin.right - headingWidth, availableHeight = size.h - margin.top - margin.bottom - headingHeight
      let scale = layout.scale === 'Custom' ? layout.customScale : 1
      if (layout.scale === 'FitWidth' || layout.scale === 'FitPage') scale = Math.min(scale, availableWidth / Math.max(1e-7, dataWidth + titleWidth))
      if (layout.scale === 'FitHeight' || layout.scale === 'FitPage') scale = Math.min(scale, availableHeight / Math.max(1e-7, dataHeight + titleHeight))
      if (!Number.isFinite(scale) || scale <= 0) throw new SheetPrintError('SHEET_PRINT_SCALE', '无法计算有效打印缩放。')
      const bodyLimit = (limit: number | null, repeat?: SheetPrintAxisRange) => {
        const count = repeat ? repeat.end - repeat.start + 1 : 0
        return limit === null || limit <= count ? null : limit - count
      }
      const rowPages = rows.length ? paginateSheetPrintAxis(axes.rows, rows, availableHeight / scale - titleHeight, bodyLimit(layout.maxRowsEachPage, titleRows), local?.rowBreaks, maxPages) : [[]]
      const columnPages = columns.length ? paginateSheetPrintAxis(axes.columns, columns, availableWidth / scale - titleWidth, bodyLimit(layout.maxColumnsEachPage, titleColumns), local?.columnBreaks, maxPages) : [[]]
      if (pages.length + rowPages.length * columnPages.length > maxPages) throw new SheetPrintError('SHEET_PRINT_LIMIT', '总打印页数超过任务预算。')
      const coordinates = rowPages.flatMap((_rows, row) => columnPages.map((_columns, column) => ({ row, column })))
      if (layout.pageOrder === 'downThenOver') coordinates.sort((a, b) => a.column - b.column || a.row - b.row)
      for (const coordinate of coordinates) {
        const dataRows = rowPages[coordinate.row]!, dataColumns = columnPages[coordinate.column]!,
          rowSlices = [...titleRows && titleHeight > 0 ? [{ start: titleRows.start, end: titleRows.end, offset: 0, length: titleHeight, repeat: true }] : [], ...dataRows.map(item => ({ ...item, repeat: false }))],
          colSlices = [...titleColumns && titleWidth > 0 ? [{ start: titleColumns.start, end: titleColumns.end, offset: 0, length: titleWidth, repeat: true }] : [], ...dataColumns.map(item => ({ ...item, repeat: false }))]
        const contentWidth = colSlices.reduce((sum, item) => sum + item.length * scale, 0), contentHeight = rowSlices.reduce((sum, item) => sum + item.length * scale, 0),
          align = (space: number, extent: number, mode: SheetPrintRenderConfig['hAlign']) => mode === 'End' ? Math.max(0, space - extent) : mode === 'Middle' ? Math.max(0, (space - extent) / 2) : 0,
          left = margin.left + headingWidth + align(availableWidth, contentWidth, render.hAlign), top = margin.top + headingHeight + align(availableHeight, contentHeight, render.vAlign)
        const fragments: SheetPrintFragment[] = []
        let y = top
        for (const row of rowSlices) {
          let x = left
          for (const col of colSlices) {
            fragments.push({ range: { startRow: row.start, endRow: row.end, startCol: col.start, endCol: col.end }, sourceX: axes.columns.offset(col.start) + col.offset,
              sourceY: axes.rows.offset(row.start) + row.offset, rect: { x, y, width: col.length * scale, height: row.length * scale }, repeatRow: row.repeat, repeatColumn: col.repeat })
            x += col.length * scale
          }
          y += row.length * scale
        }
        pages.push({ id: `${source.id}:${areaIndex}:${rangeIndex}:${coordinate.row}:${coordinate.column}`, sheetId: source.id, sheetName: source.name, areaIndex,
          number: pages.length + 1, total: 0, sheetNumber: 0, sheetTotal: 0, size, margin, scale, layout, render, fragments })
        if (++processed % 32 === 0) await yieldSheetPrint(context)
      }
      targets.push({ sheetId: source.id, range })
      if (titleRows) targets.push({ sheetId: source.id, range: { startRow: titleRows.start, endRow: titleRows.end, startCol: range.startCol, endCol: range.endCol } })
      if (titleColumns) targets.push({ sheetId: source.id, range: { startRow: range.startRow, endRow: range.endRow, startCol: titleColumns.start, endCol: titleColumns.end } })
      if (titleRows && titleColumns) targets.push({ sheetId: source.id, range: { startRow: titleRows.start, endRow: titleRows.end, startCol: titleColumns.start, endCol: titleColumns.end } })
      context.onProgress?.('layout', areaIndex + 1, requested.length); await yieldSheetPrint(context)
    }
  }
  const totals = new Map<string, number>(), counters = new Map<string, number>()
  for (const page of pages) totals.set(page.sheetId, (totals.get(page.sheetId) ?? 0) + 1)
  for (const page of pages) {
    const index = counters.get(page.sheetId) ?? 0; counters.set(page.sheetId, index + 1)
    page.total = pages.length; page.sheetTotal = totals.get(page.sheetId)!; page.sheetNumber = (settings.sheets?.[page.sheetId]?.firstPageNumber ?? 1) + index
    if (settings.sheets?.[page.sheetId]?.firstPageNumber !== undefined) page.number = page.sheetNumber
  }
  if (!pages.length) throw new SheetPrintError('SHEET_PRINT_EMPTY', '没有可见的打印内容。')
  assertSheetPrintTask(context); return { pages, sheets, sourceSheets: view.sheets, settings, targets }
}
