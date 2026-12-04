import type { SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { sheetTableThemeByName } from './sheet-table-style.ts'
import { resolveSheetCellStyle, resolveSheetStyleSource, sheetAxisStyleSource, sheetCellDirectStyle } from '../sheet-workbench/sheet-style-inheritance.ts'
import { captureSheetTableTotalsStyleDependencies, normalizeSheetTableTotalsRowSource } from './sheet-table-totals-source.ts'

/** Resolve catalog names for the format adapter, preserving a detached theme
 * definition. The editor's workbook and authored catalog remain unchanged. */
export interface WorkbookTableThemeExportContext extends Omit<WorkbookModel, 'tables'> {
  tables?: Array<SheetTableModel & { styleCatalogName?: string }>
  rangeThemeOrder: string[]
}
export function workbookTableThemeExportContext(workbook: WorkbookModel): WorkbookTableThemeExportContext {
  const tables = workbook.tables?.map(table => {
    const definition = table.styleDefinition ?? (table.nativeStyleSource ? undefined : sheetTableThemeByName(table.styleName, workbook))
    const catalog = !table.styleDefinition && !table.nativeStyleSource && definition === workbook.rangeThemes?.[table.styleName]
    let current = definition ? { ...table, styleDefinition: cloneModel(definition), styleCatalogName: catalog ? table.styleName : undefined } : table
    if (current.totalsRowSource) {
      current = { ...current, totalsRowSource: cloneModel(current.totalsRowSource) }
      for (const saved of Object.values(current.totalsRowSource!.columns)) {
        const styles = captureSheetTableTotalsStyleDependencies({ ...workbook, styles: { ...saved.styles, ...workbook.styles } }, saved.cell)
        if (Object.keys(styles).length) saved.styles = styles
      }
      current.totalsRowSource = normalizeSheetTableTotalsRowSource(current.totalsRowSource, current)
    }
    return current
  })
  const nativeContext = { ...workbook, includeTableStyles: false }
  let sparseStyles = 0
  return { ...workbook, tables, rangeThemeOrder: Object.keys(workbook.rangeThemes ?? {}),
    defaultStyle: resolveSheetStyleSource(workbook.defaultStyle, workbook),
    sheets: workbook.sheets.map(sheet => {
      const themed = tables?.filter(table => table.sheetId === sheet.id && table.styleDefinition)
      const hasAxisStyles = sheet.defaultStyle != null || !!(sheet.rowStyleSpans?.length || sheet.columnStyleSpans?.length
        || sheet.rowStyles || sheet.columnStyles)
      if (!themed?.length && !hasAxisStyles) return sheet
      const cells = { ...sheet.cells }
      for (const [key, cell] of Object.entries(cells)) {
        const inTable = themed?.some(table => cell.row >= table.range.startRow && cell.row <= table.range.endRow && cell.col >= table.range.startCol && cell.col <= table.range.endCol)
        const onStyledAxis = hasAxisStyles && (sheet.defaultStyle != null || sheetAxisStyleSource(sheet, 'row', cell.row) != null
          || sheetAxisStyleSource(sheet, 'column', cell.col) != null)
        if (!inTable && !onStyledAxis) continue
        cells[key] = { ...cell, style: resolveSheetCellStyle(sheet, cell.row, cell.col, cell, nativeContext),
          authoredStyle: cloneModel(sheetCellDirectStyle(cell, workbook) ?? {}), authoredStyleReference: undefined, clearedStyleProperties: undefined }
      }
      for (const table of themed ?? []) if (!table.showTotalsRow) for (let column = table.range.startCol; column <= table.range.endCol; column++) {
        const row = table.range.endRow, key = `${row}:${column}`
        if (cells[key]) continue
        if (++sparseStyles > 100_000) throw new RangeError('表格末行样式投影超过当前导出稀疏格预算。')
        cells[key] = { id: key, row, col: column, value: null, formula: null, display: '',
          style: resolveSheetCellStyle(sheet, row, column, undefined, nativeContext), authoredStyle: {} }
      }
      return { ...sheet, cells }
    }),
  }
}
