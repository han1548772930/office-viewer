import type { PivotAxisOutputEntry, PivotFieldModel, PivotTableModel } from '../../../domain/model.ts'
import type { RenderRect } from '../../../rendering/contracts.ts'
import { intersectRect } from '../../../rendering/geometry.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../../rendering/spreadsheet/layout.ts'
import { cellAddress } from '../../../rendering/spreadsheet/layout.ts'
import { sheetViewCellAt } from '../../../services/excelViewAdapter.ts'
import { getPivotFieldFilterCategories } from './pivot-filter-predicate.ts'
import { pivotTableCellCollapseTarget, pivotTableFilterCellAvailable, pivotTableFilterCells, pivotTableReportLayout } from './pivot-table-report-layout.ts'

export const SHEET_PIVOT_TABLE_BUTTON_SIZE = 16
export const SHEET_PIVOT_TABLE_BUTTON_PADDING = 1
export const SHEET_PIVOT_TABLE_FILTER_DELAY_MS = 200
export interface SheetPivotTableCanvasControl {
  key: string
  kind: 'filter' | 'collapse'
  pivotTableId: string
  tableFieldId: string
  row: number
  col: number
  label: string
  filtered: boolean
  sort?: 'ascending' | 'descending'
  collapsed: boolean
  disabled: boolean
  rect: RenderRect
  clipPath: string
}
export interface SheetPivotTableCanvasControlOptions {
  direction: 'ltr' | 'rtl'
  canUse(report: PivotTableModel, kind: SheetPivotTableCanvasControl['kind'], row: number, col: number):
    { visible: boolean; disabled: boolean }
}
export interface SheetPivotTableCanvasCommandInput {
  unitId: string
  subUnitId: string
  hostSheetId: string
  pivotTableId: string
  tableFieldId: string
  row: number
  col: number
  collapse?: boolean
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedUserId: string
}
const axisIndexes = new WeakMap<NonNullable<PivotTableModel['axisOutput']>, {
  rows: Map<number, PivotAxisOutputEntry>; columns: Map<number, PivotAxisOutputEntry>
}>()
function indexes(axis: NonNullable<PivotTableModel['axisOutput']>) {
  let result = axisIndexes.get(axis)
  if (!result) {
    result = { rows: new Map(axis.rowAxis.map(item => [item.index, item])), columns: new Map(axis.columnAxis.map(item => [item.index, item])) }
    axisIndexes.set(axis, result)
  }
  return result
}

/** Project only visible members of the retained report; scrolling never recalculates the pivot. */
export function sheetPivotTableCanvasControls(geometry: SpreadsheetGeometry, viewport: GridViewport,
  reports: readonly PivotTableModel[], options: SheetPivotTableCanvasControlOptions): SheetPivotTableCanvasControl[] {
  const controls: SheetPivotTableCanvasControl[] = [], panes = geometry.panes(viewport)
  for (const report of reports) {
    const range = report.outputRange, axis = report.axisOutput
    if (!range || report.anchor.subUnitId !== geometry.sheet.id) continue
    const layout = pivotTableReportLayout(report), filters = pivotTableFilterCells(report), indexed = axis ? indexes(axis) : undefined
    const headings = filters.filter(cell => cell.field.area !== 'filter')
    const headingsCurrent = headings.length > 0 && headings.every(cell => pivotTableFilterCellAvailable(cell,
      geometry.sheet.cells[cellAddress(cell.row, cell.col)]?.metadata, report.id))
    const add = (kind: SheetPivotTableCanvasControl['kind'], row: number, col: number, field: PivotFieldModel,
      item: PivotAxisOutputEntry | undefined, paneIndex: number) => {
      const pane = panes[paneIndex]!, permission = options.canUse(report, kind, row, col)
      if (!permission.visible || !pane.rows.includes(row) || !pane.columns.includes(col)) return
      const cell = geometry.cellRect(row, col, viewport, false), zoom = viewport.zoom
      if (cell.width < 8 * zoom || cell.height < 8 * zoom) return
      const size = SHEET_PIVOT_TABLE_BUTTON_SIZE * zoom, padding = SHEET_PIVOT_TABLE_BUTTON_PADDING * zoom
      const right = kind === 'filter' ? options.direction !== 'rtl' : options.direction === 'rtl'
      const rect = { x: right ? cell.x + cell.width - size - padding : cell.x + padding,
        y: kind === 'filter' ? cell.y + cell.height - size - padding : cell.y + padding, width: size, height: size }
      const clip = intersectRect(intersectRect(rect, cell), pane.clip)
      if (clip.width <= 0 || clip.height <= 0) return
      const state = report.collapseInfo?.[field.id], member = String(item?.fieldFilters[field.id] ?? '')
      const collapsed = state === true || Boolean(state && typeof state === 'object' && Object.hasOwn(state, member) && state[member] === true)
      controls.push({ key: `${report.id}:${kind}:${row}:${col}:${paneIndex}`, kind, pivotTableId: report.id, tableFieldId: field.id,
        row, col, label: field.displayName ?? field.name, filtered: getPivotFieldFilterCategories(field).size > 0,
        sort: field.sort === 'ascending' || field.sort === 'descending' ? field.sort : undefined, collapsed, disabled: permission.disabled, rect,
        clipPath: `inset(${Math.max(0, clip.y - rect.y)}px ${Math.max(0, rect.x + rect.width - clip.x - clip.width)}px ${Math.max(0, rect.y + rect.height - clip.y - clip.height)}px ${Math.max(0, clip.x - rect.x)}px)` })
    }
    for (const [paneIndex, pane] of panes.entries()) {
      for (const cell of filters) {
        const metadata = sheetViewCellAt(geometry.sheet, cell.row, cell.col)?.metadata
        if (pivotTableFilterCellAvailable(cell, metadata, report.id)) add('filter', cell.row, cell.col, cell.field, undefined, paneIndex)
      }
      if (!axis || !indexed || axis.headerRows !== layout.headerRows || !headingsCurrent) continue
      const member = (row: number, col: number, entry: PivotAxisOutputEntry, area: 'row' | 'column') => {
        const target = pivotTableCellCollapseTarget(report, row, col, area === 'row'
          ? { rowAxis: [entry], columnAxis: [] } : { rowAxis: [], columnAxis: [entry] })
        if (!target || target.level >= (area === 'row' ? layout.rows : layout.columns).length - 1 || entry.kind === 'grand-total') return
        const cell = geometry.sheet.cells[cellAddress(row, col)], value = entry.fieldFilters[target.field.id]
        if (!cell || cell.metadata?.pivotTableId !== report.id) return
        if (cell.rawValue === null || cell.rawValue === undefined && cell.value === '') {
          const previous = (area === 'row' ? indexed.rows : indexed.columns).get(entry.index - 1)
          const fields = area === 'row' ? layout.rows : layout.columns
          if (value !== null && value !== '' || previous && fields.slice(0, target.level + 1).every(field =>
            Object.hasOwn(previous.fieldFilters, field.id) && Object.is(previous.fieldFilters[field.id], entry.fieldFilters[field.id]))) return
        }
        add('collapse', row, col, target.field, entry, paneIndex)
      }
      for (const row of pane.rows) {
        const entry = indexed.rows.get(row - range.startRow)
        if (!entry) continue
        if (layout.compact) member(row, range.startCol + layout.compactLabelColumn, entry, 'row')
        else layout.rows.forEach((_field, index) => member(row, range.startCol + layout.rowLabelColumn(index), entry, 'row'))
      }
      for (const col of pane.columns) {
        const entry = indexed.columns.get(col - range.startCol)
        if (!entry) continue
        layout.columns.forEach((_field, level) => member(range.startRow + layout.columnMemberRow(level), col, entry, 'column'))
      }
    }
  }
  return controls
}
