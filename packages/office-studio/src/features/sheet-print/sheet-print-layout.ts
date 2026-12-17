import { SheetAxes, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import { worksheetHiddenState } from '../sheet-workbench/sheet-worksheet-visibility.ts'
import { printableFrame, sheetPrintVisibility } from './sheet-print-drawings.ts'
import { sheetImageFrame } from '../sheet-images/sheet-image-placement.ts'
import { sheetShapeDrawingGeometry, sheetShapeFrame } from '../sheet-shapes/sheet-shape-placement.ts'
import { resolveSlicerBounds, slicerDrawingGeometry } from '../slicer/slicer-drawing.ts'
import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import type { SheetPrintAxisRange, SheetPrintLayoutConfig, SheetPrintRenderConfig, SheetPrintSelection, SheetPrintSettings, SheetPrintSheetSettings } from '../../domain/sheet-print.ts'
import type { RenderRect } from '../../rendering/contracts.ts'
import { toExcelWorkbookView, type ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { AxisIndex, GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH, SpreadsheetGeometry, type SpreadsheetRenderSheet } from '../../rendering/spreadsheet/layout.ts'
import { drawingAffineBounds } from '../../domain/drawing-affine.ts'
import { chartDrawingWorldBounds } from '../charts/chart-drawing-affine.ts'
import { sheetImageGeometryRange } from '../sheet-images/sheet-image-layout.ts'
import { normalizeSheetPrintSettings, normalizeSheetPrintLayout, normalizeSheetPrintRender, normalizeSheetPrintRange, sheetPrintFitPages, sheetPrintMargins, sheetPrintPageSize, SheetPrintError } from './sheet-print-model.ts'

export interface SheetPrintTaskOptions {
  defaultNoteSize?: import('../sheet-workbench/sheet-note-options.ts').SheetNoteSize
  signal?: AbortSignal; current?: () => boolean; maxPages?: number; maxWorkingBytes?: number
  onProgress?(stage: 'layout' | 'media' | 'render', completed: number, total: number): void
}
export interface SheetPrintAxisSlice { start: number; end: number; offset: number; length: number; repeat?: true }
export interface SheetPrintFragment { range: CellRange; sourceX: number; sourceY: number; rect: RenderRect; repeatRow: boolean; repeatColumn: boolean }
export interface SheetPrintPage {
  id: string; sheetId: string; sheetName: string; areaIndex: number; number: number; total: number; sheetNumber: number; sheetTotal: number
  size: { w: number; h: number }; margin: { top: number; right: number; bottom: number; left: number }; scale: number
  layout: SheetPrintLayoutConfig; render: SheetPrintRenderConfig; fragments: SheetPrintFragment[]
}
export interface SheetPrintSheetPlan { sheet: SpreadsheetRenderSheet; geometry: SpreadsheetGeometry; ranges: CellRange[]; usesPrintArea: boolean; fullCommentAppendix?: true }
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
function repeatedTitle(axis: AxisIndex, repeat: SheetPrintAxisRange | undefined, start: number): SheetPrintAxisSlice | undefined {
  if (!repeat || start <= repeat.start) return undefined
  // ONLYOFFICE 99dbe255 sdkjs/cell/sdk-all.js:10683 copies only titles above the page start.
  const range = { start: repeat.start, end: Math.min(repeat.end, start - 1) }, length = width(axis, range)
  return length > 0 ? { ...range, offset: 0, length, repeat: true } : undefined
}
/** Axis pagination queries sparse prefix sums; oversized single rows/columns
 * produce successive clipped slices instead of losing their trailing content. */
function* printAxisPages(axis: AxisIndex, ranges: readonly SheetPrintAxisRange[], capacity: number, maxCount: number | null,
  stops: readonly number[], repeat?: SheetPrintAxisRange): Generator<SheetPrintAxisSlice[]> {
  const pageSpaceError = () => new SheetPrintError('SHEET_PRINT_PAGE_SIZE', '重复标题与页边距没有留下正文空间。')
  if (!Number.isFinite(capacity) || capacity <= 0) throw pageSpaceError()
  let current: SheetPrintAxisSlice[] = [], used = 0, count = 0, bodyCapacity = capacity, bodyMaximum = maxCount
  const flush = () => { const page = current; current = []; used = 0; count = 0; return page }
  for (const range of ranges) {
    let start = range.start, nextBreak = 0
    while (nextBreak < stops.length && stops[nextBreak]! < start) nextBreak++
    while (start <= range.end) {
      const visible = axis.nextVisible(start, 1); if (visible === undefined || visible > range.end) break
      start = visible
      const nextStop = stops[nextBreak]
      if (nextStop !== undefined && nextStop <= start) {
        while (nextBreak < stops.length && stops[nextBreak]! <= start) nextBreak++
        if (count) yield flush()
      }
      if (!count) {
        const title = repeatedTitle(axis, repeat, start), titleCount = title ? title.end - title.start + 1 : 0
        current = title ? [title] : []
        bodyCapacity = capacity - (title?.length ?? 0)
        bodyMaximum = maxCount === null || maxCount <= titleCount ? null : maxCount - titleCount
        if (bodyCapacity <= 1e-7) throw pageSpaceError()
      }
      const size = axis.size(start)
      if (size > bodyCapacity + 1e-7) {
        if (count) { yield flush(); continue }
        for (let offset = 0; offset < size - 1e-7; offset += bodyCapacity) {
          yield [...current, { start, end: start, offset, length: Math.min(bodyCapacity, size - offset) }]
        }
        flush()
        start++; continue
      }
      if (size > bodyCapacity - used + 1e-7 || bodyMaximum !== null && count >= bodyMaximum) { yield flush(); continue }
      const base = axis.offset(start), available = bodyCapacity - used
      let end = Math.min(range.end, axis.locate(base + available), (stops[nextBreak] ?? Infinity) - 1,
        bodyMaximum === null ? range.end : start + bodyMaximum - count - 1)
      while (end > start && axis.offset(end + 1) - base > available + 1e-7) end--
      const length = axis.offset(end + 1) - base
      current.push({ start, end, offset: 0, length }); used += length; count += end - start + 1; start = end + 1
      if (used >= bodyCapacity - 1e-7 || bodyMaximum !== null && count >= bodyMaximum) yield flush()
    }
  }
  if (count) yield flush()
}
export function paginateSheetPrintAxis(axis: AxisIndex, ranges: readonly SheetPrintAxisRange[], capacity: number, maxCount: number | null,
  manualBreaks: readonly number[] = [], maxPages = 10000, repeat?: SheetPrintAxisRange): SheetPrintAxisSlice[][] {
  const result: SheetPrintAxisSlice[][] = []
  for (const page of printAxisPages(axis, ranges, capacity, maxCount, [...manualBreaks].sort((a, b) => a - b), repeat)) {
    if (result.length === maxPages) throw new SheetPrintError('SHEET_PRINT_LIMIT', '分页数量超过任务预算。')
    result.push(page)
  }
  return result
}
function fitAxisPercent(axis: AxisIndex, range: SheetPrintAxisRange, capacity: number, pageLimit: number,
  repeat: SheetPrintAxisRange | undefined, highest: number): number {
  const fits = (percent: number): boolean => {
    let pages = 0
    try {
      for (const _page of printAxisPages(axis, [range], capacity * 100 / percent, null, [], repeat)) {
        if (++pages > pageLimit) return false
      }
      return true
    } catch (error) {
      if (error instanceof SheetPrintError && error.code === 'SHEET_PRINT_PAGE_SIZE') return false
      throw error
    }
  }
  if (highest <= 10 || fits(highest)) return highest
  // Native fit stays between 10% and 100%. The actual cell boundaries and repeated titles determine the page count.
  let low = 10, high = highest - 1
  while (low < high) {
    const candidate = Math.ceil((low + high) / 2)
    if (fits(candidate)) low = candidate; else high = candidate - 1
  }
  return low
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
function usedRange(workbook: WorkbookModel, sheet: SpreadsheetRenderSheet, geometry: SpreadsheetGeometry, includePinned: boolean, draft: boolean): CellRange {
  let endRow = 0, endCol = 0
  for (const address of Object.keys(sheet.cells)) {
    const match = /^([A-Z]+)([1-9]\d*)$/i.exec(address); if (!match) continue
    let col = 0; for (const char of match[1]!.toUpperCase()) col = col * 26 + char.charCodeAt(0) - 64
    endRow = Math.max(endRow, Number(match[2]) - 1); endCol = Math.max(endCol, col - 1)
  }
  for (const merge of geometry.merges) { endRow = Math.max(endRow, merge.endRow); endCol = Math.max(endCol, merge.endColumn) }
  const visible = draft ? () => false : sheetPrintVisibility(workbook, sheet.id)
  for (const image of draft ? [] : sheet.images ?? []) {
    if (!visible('image', image) || !printableFrame(sheetImageFrame(image, geometry))) continue
    const range = sheetImageGeometryRange(geometry, image)
    endRow = Math.max(endRow, range.endRow); endCol = Math.max(endCol, range.endCol)
  }
  const addBounds = (bounds: { left: number; top: number; width: number; height: number }) => {
    endRow = Math.max(endRow, geometry.rows.locate(Math.max(0, bounds.top + bounds.height - 1e-7)))
    endCol = Math.max(endCol, geometry.columns.locate(Math.max(0, bounds.left + bounds.width - 1e-7)))
  }
  for (const chart of draft ? [] : workbook.charts ?? []) if (chart.sheetId === sheet.id && visible('chart', chart)) { const bounds = chartDrawingWorldBounds(chart); addBounds({ ...bounds, left: bounds.left - GRID_HEADER_WIDTH, top: bounds.top - GRID_HEADER_HEIGHT }) }
  const source = workbook.sheets.find(item => item.id === sheet.id)
  for (const shape of draft ? [] : source?.shapes ?? []) {
    if (!visible('shape', shape) || !printableFrame(sheetShapeFrame(shape, geometry))) continue
    addBounds(drawingAffineBounds(sheetShapeDrawingGeometry(shape, geometry)))
  }
  // Merges are included above. A standalone VML popup is authorized and
  // paginated by its author cell, never by the far edge of its floating box.
  if (includePinned) for (const note of source?.cellNotes ?? []) {
    if (!note.visible || geometry.rows.offset(note.row + 1) <= geometry.rows.offset(note.row)
      || geometry.columns.offset(note.col + 1) <= geometry.columns.offset(note.col)) continue
    endRow = Math.max(endRow, note.row)
    endCol = Math.max(endCol, note.col)
  }
  for (const slicer of draft ? [] : workbook.slicers ?? []) if (slicer.hostSheetId === sheet.id) {
    if (!visible(slicer.type, slicer) || !printableFrame(resolveSlicerBounds(slicer, geometry))) continue
    addBounds(drawingAffineBounds(slicerDrawingGeometry(slicer, geometry)))
  }
  return { startRow: 0, startCol: 0, endRow: Math.min(1048575, endRow), endCol: Math.min(16383, endCol) }
}
/** The automatic grid may be entirely hidden even though an annotation on
 * an otherwise unused cell still has a visible, printable owner. */
function firstAppendixOwner(source: WorkbookModel['sheets'][number], geometry: SpreadsheetGeometry): CellRange | undefined {
  for (const items of [source.cellNotes, source.cellThreads]) for (const item of items ?? []) {
    const merge = geometry.mergeAt(item.row, item.col)
    const range = { startRow: merge?.startRow ?? item.row, endRow: merge?.endRow ?? item.row,
      startCol: merge?.startColumn ?? item.col, endCol: merge?.endColumn ?? item.col }
    const row = geometry.rows.nextVisible(range.startRow, 1), col = geometry.columns.nextVisible(range.startCol, 1)
    if (row !== undefined && row <= range.endRow && col !== undefined && col <= range.endCol) return range
  }
}
function repeatBand(config: SheetPrintSheetSettings | undefined, sheet: ExcelSheetView, axis: SheetAxis, layout: SheetPrintLayoutConfig): SheetPrintAxisRange | undefined {
  const explicit = axis === SheetAxes.Row ? config?.repeatRows : config?.repeatColumns
  if (explicit) return explicit
  const count = axis === SheetAxes.Row ? sheet.freeze?.rows : sheet.freeze?.columns
  return count && layout.freeze.includes(axis === SheetAxes.Row ? 'Row' : 'Column') ? { start: 0, end: count - 1 } : undefined
}
export async function planSheetPrint(workbook: WorkbookModel, input: SheetPrintSettings, context: SheetPrintTaskOptions & {
  activeSheetId?: string; selections?: readonly SheetPrintSelection[]; ignorePrintArea?: boolean
} = {}): Promise<SheetPrintPlan> {
  assertSheetPrintTask(context)
  const settings = normalizeSheetPrintSettings(input), sheets = new Map<string, SheetPrintSheetPlan>(), pages: SheetPrintPage[] = [], targets: SheetPrintPlan['targets'] = []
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
  else for (const sheet of workbook.sheets) if (worksheetHiddenState(sheet) === 0) requested.push({ id: sheet.id })
  // Cross-sheet sparkline sources still need their cells, styles and axes. Do
  // not read or normalize unrelated drawing collections (including accessors).
  const hosts = new Set(requested.map(target => target.id))
  const view = toExcelWorkbookView({ ...workbook, sheets: workbook.sheets.map(sheet => {
    if (hosts.has(sheet.id) && !settings.sheets?.[sheet.id]?.draft) return sheet
    const fields = Object.getOwnPropertyDescriptors(sheet)
    delete fields.shapes
    delete fields.images
    delete fields.drawingState
    delete fields.backgroundImage
    return Object.defineProperties({}, fields) as typeof sheet
  }) })
  let processed = 0, visibleAreas = 0
  const candidates = requested.flatMap((target, areaIndex) => {
    assertSheetPrintTask(context)
    const source = view.sheets.find(sheet => sheet.id === target.id)
    if (!source) throw new SheetPrintError('SHEET_PRINT_SOURCE', '打印目标工作表已关闭。')
    const local = settings.sheets?.[source.id], layout = normalizeSheetPrintLayout({ ...settings.layout, ...local?.layout }), render = normalizeSheetPrintRender({ ...settings.render, ...local?.render })
    const titleRows = repeatBand(local, source, 'row', layout), titleColumns = repeatBand(local, source, 'column', layout)
    // Sparse axes cover the Office grid without allocating a row per index.
    // An explicit blank range or an absolute drawing may exceed used cells.
    const previous = sheets.get(source.id), printable: SpreadsheetRenderSheet = previous?.sheet ?? { ...printSheet(source, local?.draft ? { ...render, gridlines: false } : render), rowCount: 1048576, columnCount: 16384 },
      axes = previous?.geometry ?? new SpreadsheetGeometry(printable)
    const usesPrintArea = !target.range && !context.ignorePrintArea
    const ranges = target.range ? [target.range] : usesPrintArea && local?.printAreas !== undefined ? local.printAreas : [usedRange(workbook, printable, axes, local?.cellComments === 'asDisplayed', local?.draft === true)]
    if (!ranges.length) throw new SheetPrintError('SHEET_PRINT_EMPTY_AREA', '此工作表的打印区域已为空，请重新设置打印区域或清除区域设置。')
    const sheetPlan: SheetPrintSheetPlan = previous ?? { sheet: printable, geometry: axes, ranges: [], usesPrintArea: false }
    const size = sheetPrintPageSize(layout), margin = sheetPrintMargins(layout)
    const anyHeader = render.isCustomHeaderFooter ? Object.values(render.headerFooterSetting).some(Boolean) : render.headerFooter.length > 0
    if (anyHeader) { margin.top = Math.max(margin.top, 24); margin.bottom = Math.max(margin.bottom, 24) }
    const headingWidth = render.rowColumnHeadings ? 40 : 0, headingHeight = render.rowColumnHeadings ? 22 : 0
    const availableWidth = size.w - margin.left - margin.right - headingWidth, availableHeight = size.h - margin.top - margin.bottom - headingHeight
    const fit = sheetPrintFitPages(layout)
    return ranges.flatMap((range, rangeIndex) => {
      const row = axes.rows.nextVisible(range.startRow, 1), col = axes.columns.nextVisible(range.startCol, 1)
      const appendixOnly = row === undefined || col === undefined || row > range.endRow || col > range.endCol
      if (appendixOnly) {
        if (local?.cellComments !== 'atEnd' || target.range || usesPrintArea && local.printAreas !== undefined) return []
        const owner = firstAppendixOwner(workbook.sheets.find(sheet => sheet.id === source.id)!, axes)
        if (!owner) return []
        range = owner
      }
      if (!appendixOnly && ++visibleAreas > maxPages) throw new SheetPrintError('SHEET_PRINT_LIMIT', '总打印页数超过任务预算。')
      sheetPlan.ranges.push(range)
      sheetPlan.usesPrintArea ||= usesPrintArea
      if (local?.cellComments === 'atEnd' && !target.range && (!usesPrintArea || local.printAreas === undefined)) {
        sheetPlan.fullCommentAppendix = true
      }
      if (!previous) sheets.set(source.id, sheetPlan)
      return [{ source, local, layout, render, axes, areaIndex, rangeIndex, range, appendixOnly, titleRows, titleColumns,
        size, margin, headingWidth, headingHeight, availableWidth, availableHeight, fit,
        rowRange: { start: range.startRow, end: range.endRow }, colRange: { start: range.startCol, end: range.endCol } }]
    })
  })
  // An automatic full-sheet target may have only comments while another
  // target supplies a printable grid on the same sheet. The appendix belongs
  // after that grid. Reserve a placeholder only for a sheet without any grid.
  const grids = new Set(candidates.filter(area => !area.appendixOnly).map(area => area.source.id))
  const appendixSlots = new Map<string, number>()
  candidates.forEach((area, index) => {
    if (area.appendixOnly && !grids.has(area.source.id)) appendixSlots.set(area.source.id, index)
  })
  const areas = candidates.filter((area, index) => !area.appendixOnly || appendixSlots.get(area.source.id) === index)
  const percentBySheet = new Map<string, number>()
  for (const [index, area] of areas.entries()) {
    const { source, fit, axes, colRange, rowRange, availableWidth, availableHeight, titleColumns, titleRows } = area
    if (!fit || area.appendixOnly) continue
    let percent = percentBySheet.get(source.id) ?? 100
    if (fit.width && fit.width <= maxPages) percent = fitAxisPercent(axes.columns, colRange, availableWidth, fit.width, titleColumns, percent)
    if (fit.height && fit.height <= maxPages) percent = fitAxisPercent(axes.rows, rowRange, availableHeight, fit.height, titleRows, percent)
    percentBySheet.set(source.id, percent)
    if (index % 16 === 15) await yieldSheetPrint(context)
  }
  for (const area of areas) {
      assertSheetPrintTask(context)
      const { source, local, layout, render, axes, areaIndex, rangeIndex, range, titleRows, titleColumns, rowRange, colRange,
        size, margin, headingWidth, headingHeight, availableWidth, availableHeight, fit } = area
      if (area.appendixOnly) {
        if (pages.length >= maxPages) throw new SheetPrintError('SHEET_PRINT_LIMIT', '总打印页数超过任务预算。')
        pages.push({ id: `${source.id}:${areaIndex}:${rangeIndex}:comments`, sheetId: source.id, sheetName: source.name, areaIndex,
          number: pages.length + 1, total: 0, sheetNumber: 0, sheetTotal: 0, size, margin, scale: 1, layout, render, fragments: [] })
        targets.push({ sheetId: source.id, range })
        context.onProgress?.('layout', areaIndex + 1, requested.length)
        await yieldSheetPrint(context)
        continue
      }
      const scale = fit ? percentBySheet.get(source.id)! / 100 : layout.scale === 'Custom' ? layout.customScale : 1
      const rowPages = paginateSheetPrintAxis(axes.rows, [rowRange], availableHeight / scale, layout.maxRowsEachPage,
        fit?.height ? [] : local?.rowBreaks, maxPages, titleRows)
      const columnPages = paginateSheetPrintAxis(axes.columns, [colRange], availableWidth / scale, layout.maxColumnsEachPage,
        fit?.width ? [] : local?.columnBreaks, maxPages, titleColumns)
      if (pages.length + rowPages.length * columnPages.length > maxPages) throw new SheetPrintError('SHEET_PRINT_LIMIT', '总打印页数超过任务预算。')
      const coordinates = rowPages.flatMap((_rows, row) => columnPages.map((_columns, column) => ({ row, column })))
      if (layout.pageOrder === 'downThenOver') coordinates.sort((a, b) => a.column - b.column || a.row - b.row)
      for (const coordinate of coordinates) {
        const rowSlices = rowPages[coordinate.row]!, colSlices = columnPages[coordinate.column]!
        const contentWidth = colSlices.reduce((sum, item) => sum + item.length * scale, 0), contentHeight = rowSlices.reduce((sum, item) => sum + item.length * scale, 0),
          align = (space: number, extent: number, mode: SheetPrintRenderConfig['hAlign']) => mode === 'End' ? Math.max(0, space - extent) : mode === 'Middle' ? Math.max(0, (space - extent) / 2) : 0,
          left = margin.left + headingWidth + align(availableWidth, contentWidth, render.hAlign), top = margin.top + headingHeight + align(availableHeight, contentHeight, render.vAlign)
        const fragments: SheetPrintFragment[] = []
        let y = top
        for (const row of rowSlices) {
          let x = left
          for (const col of colSlices) {
            fragments.push({ range: { startRow: row.start, endRow: row.end, startCol: col.start, endCol: col.end }, sourceX: axes.columns.offset(col.start) + col.offset,
              sourceY: axes.rows.offset(row.start) + row.offset, rect: { x, y, width: col.length * scale, height: row.length * scale }, repeatRow: row.repeat === true, repeatColumn: col.repeat === true })
            x += col.length * scale
          }
          y += row.length * scale
        }
        pages.push({ id: `${source.id}:${areaIndex}:${rangeIndex}:${coordinate.row}:${coordinate.column}`, sheetId: source.id, sheetName: source.name, areaIndex,
          number: pages.length + 1, total: 0, sheetNumber: 0, sheetTotal: 0, size, margin, scale, layout, render, fragments })
        if (++processed % 32 === 0) await yieldSheetPrint(context)
      }
      targets.push({ sheetId: source.id, range })
      const repeatedRows = rowPages.at(-1)?.[0], repeatedColumns = columnPages.at(-1)?.[0]
      if (repeatedRows?.repeat) targets.push({ sheetId: source.id, range: { startRow: repeatedRows.start, endRow: repeatedRows.end, startCol: range.startCol, endCol: range.endCol } })
      if (repeatedColumns?.repeat) targets.push({ sheetId: source.id, range: { startRow: range.startRow, endRow: range.endRow, startCol: repeatedColumns.start, endCol: repeatedColumns.end } })
      if (repeatedRows?.repeat && repeatedColumns?.repeat) targets.push({ sheetId: source.id, range: { startRow: repeatedRows.start, endRow: repeatedRows.end, startCol: repeatedColumns.start, endCol: repeatedColumns.end } })
      context.onProgress?.('layout', areaIndex + 1, requested.length); await yieldSheetPrint(context)
  }
  numberSheetPrintPages(pages, settings)
  if (!pages.length) throw new SheetPrintError('SHEET_PRINT_EMPTY', '没有可见的打印内容。')
  assertSheetPrintTask(context); return { pages, sheets, sourceSheets: view.sheets, settings, targets }
}

export function numberSheetPrintPages(pages: SheetPrintPage[], settings: SheetPrintSettings) {
  const totals = new Map<string, number>(), counters = new Map<string, number>()
  for (const page of pages) totals.set(page.sheetId, (totals.get(page.sheetId) ?? 0) + 1)
  for (const [position, page] of pages.entries()) {
    page.number = position + 1
    const index = counters.get(page.sheetId) ?? 0; counters.set(page.sheetId, index + 1)
    page.total = pages.length; page.sheetTotal = totals.get(page.sheetId)!; page.sheetNumber = (settings.sheets?.[page.sheetId]?.firstPageNumber ?? 1) + index
    if (settings.sheets?.[page.sheetId]?.firstPageNumber !== undefined) page.number = page.sheetNumber
  }
}
