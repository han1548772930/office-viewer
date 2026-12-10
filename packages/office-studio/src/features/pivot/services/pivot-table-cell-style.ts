import type { PivotAxisOutputEntry, PivotTableModel, SheetCellStylePatch } from '../../../domain/model.ts'
import { pivotTablePageLayout } from './pivot-table-layout-options.ts'
import { pivotTableReportLayout } from './pivot-table-report-layout.ts'

const border = () => Object.fromEntries(['top', 'bottom', 'left', 'right'].map(side => [side, { style: 'thin', color: '#b2b2b2' }]))

/** Fixed 1.6.3 sheets-pivot's default presentation, independent of aggregation. */
export function preparePivotTableCellPresentation(pivot: PivotTableModel, output: {
  headerRows: number; rowAxis: readonly PivotAxisOutputEntry[]; columnAxis: readonly PivotAxisOutputEntry[]
}) {
  const page = pivotTablePageLayout(pivot.fields, pivot.options), start = page.rows ? page.rows + 1 : 0
  const pageFields = new Map(page.fields.flatMap(item => [
    [`${item.row}:${item.column}`, item.field.id] as const, [`${item.row}:${item.column + 1}`, item.field.id] as const,
  ]))
  const rows = new Map(output.rowAxis.map(entry => [entry.index, entry]))
  const layout = pivotTableReportLayout(pivot), rowCount = layout.rows.length, cornerColumns = layout.rowHeaderCount
  const tableWidth = Math.max((output.columnAxis.at(-1)?.index ?? -1) + 1,
    cornerColumns + layout.columns.length + Number(layout.valueColumns))
  return {
    pageField(row: number, column: number): string | undefined { return pageFields.get(`${row}:${column}`) },
    style(row: number, column: number): SheetCellStylePatch {
      if (row < start) return pageFields.has(`${row}:${column}`) ? { fill: '#f4f4f5', vertical: 'middle', border: border() } : {}
      if (column >= tableWidth) return {}
      if (row < output.headerRows) return column < cornerColumns
        ? { fill: '#eceeff', font: { bold: true }, vertical: 'middle', border: border() }
        : { fill: '#1d32e9', font: { color: '#ffffff', bold: true }, vertical: 'middle', border: {} }
      const entry = rows.get(row)
      if (entry?.kind === 'grand-total') return { fill: '#1d32e9', font: { color: '#ffffff', bold: true }, vertical: 'middle', border: {} }
      if (entry?.kind === 'subtotal') return { fill: '#e6ebfa', vertical: 'middle', border: border() }
      if (column < cornerColumns) return entry?.kind === 'detail' && entry.level >= rowCount - 1
        ? { fill: '#f4f4f5', vertical: 'middle', border: border() }
        : { fill: '#e6ebfb', font: { bold: true }, vertical: 'middle', border: border() }
      return { vertical: 'middle', border: border() }
    },
  }
}
