import { SheetCopyTypes } from '../../domain/sheet-clipboard-modes.ts'
import { createBlankSheet, createCell, type CellRange, type CellScalar, type SpreadsheetSheet, type WorkbookModel } from '../../domain/model.ts'
import { chartSourceDateDelta, remapChartSourceDateCell } from '../charts/chart-source-import-dates.ts'
import { chartNativeSourceTraceSteps } from '../charts/chart-native-source.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { clipboardDependencyKey, clipboardDependencyVisibility, crossCutDateRanges, type ClipboardDependencySource } from './sheet-clipboard-cross-dependencies.ts'
import { resolveSheetCellStyle } from './sheet-style-inheritance.ts'
import { assertSheetCommandRanges, sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'

const MAX_DATA_RANGES = 512
const MAX_DATA_CELLS = 250_000
const MAX_DATA_TEXT = 16 * 1024 * 1024

interface CopiedDataCell {
  row: number
  col: number
  value: CellScalar
  numberFormat: string
  dataType?: string
  calendar?: true
  fill?: string
  fontColor?: string
}
export interface SheetClipboardObjectData extends ClipboardDependencySource {
  cells: CopiedDataCell[]
  hiddenRows: number[]
  hiddenColumns: number[]
}

export function isSheetClipboardObjectDataSheet(sheet: SpreadsheetSheet, clipboardId: string): boolean {
  return !sheet.visible && sheet.metadata?.officeClipboardObjectData === clipboardId
}

export function sheetClipboardDataIsInSelection(snapshot: SheetClipboardSnapshot, sheetId: string, range: CellRange): boolean {
  if (snapshot.source?.sheetId !== sheetId || !sheetRangeContainsCell(snapshot.source.range, range.startRow, range.startCol)
    || !sheetRangeContainsCell(snapshot.source.range, range.endRow, range.endCol)) return false
  let low = 0, high = snapshot.rows.length
  while (low < high) {
    const middle = (low + high) >>> 1
    if (snapshot.rows[middle]! < range.startRow) low = middle + 1
    else high = middle
  }
  return snapshot.rows[low] === range.startRow && snapshot.rows[low + range.endRow - range.startRow] === range.endRow
}

function dataSources(snapshot: SheetClipboardSnapshot): Map<string, ClipboardDependencySource & { tableFilterId?: string }> {
  const resources = snapshot.workbookResources, sources = new Map<string, ClipboardDependencySource & { tableFilterId?: string }>()
  const add = (sheetId: string, range: CellRange) => {
    if (!sheetClipboardDataIsInSelection(snapshot, sheetId, range)) sources.set(clipboardDependencyKey(sheetId, range), { sheetId, range })
  }
  for (const report of [...resources?.pivotTables ?? [], ...snapshot.pivotDependencies?.pivotTables ?? []]) add(report.source.subUnitId, report.source.range)
  for (const chart of [...resources?.charts ?? [], ...snapshot.pivotDependencies?.charts ?? []]) {
    if (chart.ownedPivot) add(chart.ownedPivot.source.subUnitId, chart.ownedPivot.source.range)
    else if (!chart.pivotTableId) add(chart.source.sheetId ?? chart.sheetId, chart.source.range)
  }
  for (const table of snapshot.slicerTables?.tables ?? []) {
    sources.set(clipboardDependencyKey(table.sheetId, table.range), { sheetId: table.sheetId, range: table.range, tableFilterId: table.id })
  }
  return sources
}

/** The fixed SDK transports an independent spreadsheet clipboard payload (xslData).
 * Capture the backing data of contained objects while the source can authorize it. */
export function* captureSheetClipboardObjectData(workbook: WorkbookModel, snapshot: SheetClipboardSnapshot, userId: string):
  Generator<number, SheetClipboardObjectData[]> {
  const sources = dataSources(snapshot)
  if (!sources.size) return []
  const result: SheetClipboardObjectData[] = [], dateRanges = crossCutDateRanges(workbook)
  let processed = 0, capacity = 0, text = 0
  if (sources.size > MAX_DATA_RANGES) throw new RangeError('复制的对象数据范围超出容量。')
  const readableSheet = (sheetId: string, range: CellRange) => {
    const sheet = workbook.sheets.find(item => item.id === sheetId)
    const scopes = [range, ...(sheet?.mergedRanges ?? []).filter(merge => sheetRangesIntersect(merge, range))]
    if (!sheet || !canViewWorksheetProtection(sheet, userId) || !canViewProtectedRanges(sheet, scopes, userId)) {
      throw new Error('当前用户没有复制对象数据来源的权限。')
    }
    return sheet
  }
  for (const { sheetId, range, tableFilterId } of sources.values()) {
    assertSheetCommandRanges([range])
    capacity += (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)
    if (capacity > MAX_DATA_CELLS) throw new RangeError('复制的对象数据单元格超出容量。')
    const sheet = readableSheet(sheetId, range)
    const trace = chartNativeSourceTraceSteps(workbook, { sheetId, source: { sheetId, range, orientation: 'columns' } },
      { assertNativeSourceRead: readableSheet })
    while (!trace.next().done) yield processed
    const visibility = clipboardDependencyVisibility(workbook, sheet, range, tableFilterId), cells: CopiedDataCell[] = []
    const hiddenRows: number[] = [], hiddenColumns: number[] = []
    for (let col = range.startCol; col <= range.endCol; col++) if (!visibility.columnVisible(col)) hiddenColumns.push(col)
    for (let row = range.startRow; row <= range.endRow; row++) {
      if (!visibility.rowVisible(row)) hiddenRows.push(row)
      for (let col = range.startCol; col <= range.endCol; col++) {
        if (++processed % 512 === 0) yield processed
        const cell = sheet.cells[`${row}:${col}`]
        if (!cell || cell.value === null) continue
        const style = resolveSheetCellStyle(sheet, row, col, cell, workbook)
        const dataType = cell.formula ? cell.cachedDataType : cell.dataType
        text += (typeof cell.value === 'string' ? cell.value.length : 0) + style.numberFormat.length + (dataType?.length ?? 0)
          + (style.fill?.length ?? 0) + (style.font.color?.length ?? 0)
        if (text > MAX_DATA_TEXT) throw new RangeError('复制的对象数据文本超出容量。')
        cells.push({ row, col, value: cell.value, numberFormat: style.numberFormat,
          ...(dataType ? { dataType } : {}), ...(style.fill ? { fill: style.fill } : {}), ...(style.font.color ? { fontColor: style.font.color } : {}),
          ...(dateRanges.get(sheet.id)?.some(item => sheetRangeContainsCell(item, row, col)) ? { calendar: true } : {}) })
      }
    }
    result.push({ sheetId, range: { ...range }, cells, hiddenRows, hiddenColumns })
  }
  return result
}

export function assertSheetClipboardObjectData(snapshot: SheetClipboardSnapshot): void {
  const data = snapshot.objectData
  if (data === undefined) return
  if (!snapshot.source || snapshot.copyType !== SheetCopyTypes.Copy || snapshot.formulaOnly || snapshot.externalFormat
    || !Array.isArray(data) || data.length < 1 || data.length > MAX_DATA_RANGES) throw new TypeError('剪贴板对象数据无效。')
  const expected = dataSources(snapshot)
  let capacity = 0, text = 0
  for (const item of data) {
    if (!item || !item.range || !Array.isArray(item.cells) || !Array.isArray(item.hiddenRows) || !Array.isArray(item.hiddenColumns)
      || !expected.delete(clipboardDependencyKey(item.sheetId, item.range))) throw new TypeError('剪贴板对象数据缺少对应来源。')
    const { range } = item, cellCount = (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)
    capacity += cellCount
    if (capacity > MAX_DATA_CELLS || item.cells.length > cellCount) throw new RangeError('剪贴板对象数据单元格超出容量。')
    const validAxis = (entries: number[], start: number, end: number) => entries.length <= end - start + 1
      && entries.every((index, offset) => Number.isInteger(index) && index >= start && index <= end && (!offset || index > entries[offset - 1]!))
    if (!validAxis(item.hiddenRows, range.startRow, range.endRow) || !validAxis(item.hiddenColumns, range.startCol, range.endCol)) {
      throw new TypeError('剪贴板对象数据的隐藏行列无效。')
    }
    let lastIndex = -1
    for (const cell of item.cells) {
      if (!cell || !Number.isInteger(cell.row) || !Number.isInteger(cell.col) || !sheetRangeContainsCell(range, cell.row, cell.col)
        || typeof cell.numberFormat !== 'string' || cell.dataType !== undefined && typeof cell.dataType !== 'string'
        || cell.fill !== undefined && typeof cell.fill !== 'string' || cell.fontColor !== undefined && typeof cell.fontColor !== 'string'
        || cell.calendar !== undefined && cell.calendar !== true || !['string', 'number', 'boolean'].includes(typeof cell.value)
        || typeof cell.value === 'number' && !Number.isFinite(cell.value)) throw new TypeError('剪贴板对象数据值无效。')
      const index = cell.row * 16_384 + cell.col
      if (index <= lastIndex) throw new TypeError('剪贴板对象数据单元格坐标重复或无序。')
      lastIndex = index
      text += (typeof cell.value === 'string' ? cell.value.length : 0) + cell.numberFormat.length + (cell.dataType?.length ?? 0)
        + (cell.fill?.length ?? 0) + (cell.fontColor?.length ?? 0)
      if (text > MAX_DATA_TEXT) throw new RangeError('剪贴板对象数据文本超出容量。')
    }
  }
  if (expected.size) throw new TypeError('剪贴板对象数据缺少完整来源范围。')
}

export function* materializeSheetClipboardObjectData(workbook: WorkbookModel, snapshot: SheetClipboardSnapshot):
  Generator<number, { sheets: SpreadsheetSheet[]; bindings: Map<string, ClipboardDependencySource> }> {
  const names = new Set(workbook.sheets.map(sheet => sheet.name.toLowerCase()))
  const sheets: SpreadsheetSheet[] = [], bindings = new Map<string, ClipboardDependencySource>()
  const delta = chartSourceDateDelta(snapshot.source?.date1904 ?? workbook.date1904, workbook.date1904)
  let serial = 1, processed = 0
  for (const data of snapshot.objectData ?? []) {
    let name: string
    do { name = `__ov_copy_data_${serial++}` } while (names.has(name.toLowerCase()))
    names.add(name.toLowerCase())
    const sheet = createBlankSheet(name)
    sheet.visible = false; sheet.showGridlines = false
    sheet.metadata = { hiddenState: 'veryHidden', officeClipboardObjectData: snapshot.id }
    sheet.rowCount = data.range.endRow + 1; sheet.columnCount = data.range.endCol + 1
    sheet.hiddenRows = [...data.hiddenRows]; sheet.hiddenColumns = [...data.hiddenColumns]
    for (const entry of data.cells) {
      const cell = createCell(entry.row, entry.col, entry.value)
      cell.style.numberFormat = entry.numberFormat
      if (entry.dataType) cell.dataType = entry.dataType
      if (entry.fill !== undefined) cell.style.fill = entry.fill
      if (entry.fontColor !== undefined) cell.style.font.color = entry.fontColor
      remapChartSourceDateCell(cell, delta, workbook.date1904, entry.calendar)
      sheet.cells[cell.id] = cell
      if (++processed % 512 === 0) yield processed
    }
    sheets.push(sheet)
    bindings.set(clipboardDependencyKey(data.sheetId, data.range), { sheetId: sheet.id, range: { ...data.range } })
  }
  return { sheets, bindings }
}
