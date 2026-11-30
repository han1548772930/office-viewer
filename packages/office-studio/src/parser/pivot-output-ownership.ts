import type { CellRange, PivotTableModel, WorkbookModel } from '../domain/model.ts'

type NativePivotOutput = { report: PivotTableModel; range: CellRange }

function intersects(left: CellRange, right: CellRange): boolean {
  return left.startRow <= right.endRow && left.endRow >= right.startRow
    && left.startCol <= right.endCol && left.endCol >= right.startCol
}

/** Bind decoded worksheet cells to the report whose native location owns them. */
export function bindNativePivotOutputCells(workbook: WorkbookModel): void {
  const bySheet = new Map<string, NativePivotOutput[]>()
  for (const report of workbook.pivotTables ?? []) {
    const range = report.outputRange
    if (!range) continue
    const reports = bySheet.get(report.anchor.subUnitId) ?? []
    reports.push({ report, range })
    bySheet.set(report.anchor.subUnitId, reports)
  }
  for (const sheet of workbook.sheets) {
    const reports = bySheet.get(sheet.id)
    if (!reports) continue
    const owners = reports.filter(candidate => {
      const { report, range } = candidate
      if (report.source.subUnitId === sheet.id && intersects(report.source.range, range)) return false
      return !reports.some(other => candidate !== other && intersects(range, other.range))
    })
    for (const { report } of owners) report.generatedCellKeys = []
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const owner = owners.find(({ range }) => cell.row >= range.startRow && cell.row <= range.endRow
        && cell.col >= range.startCol && cell.col <= range.endCol)
      if (!owner || (cell.metadata?.pivotTableId && cell.metadata.pivotTableId !== owner.report.id)) continue
      cell.metadata = { ...cell.metadata, pivotTableId: owner.report.id, pivotGenerated: true }
      owner.report.generatedCellKeys!.push(key)
    }
  }
}
