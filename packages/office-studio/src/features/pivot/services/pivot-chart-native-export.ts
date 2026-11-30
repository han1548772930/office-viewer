import { createBlankSheet, createCell, type ChartModel, type WorkbookModel } from '../../../domain/model.ts'
import { readPivotChartSource } from '../../charts/chart-pivot-data.ts'
import { renderPivotTable } from './pivot-engine.ts'
import { pivotRangeAddress } from './pivot-panel-state.ts'

interface OfficePivotChart extends ChartModel {
  officeOwnedPivot?: { helperSheetName: string; key: string; authorValueFields: number[] }
  officePivotProjection?: { helperSheetName: string; key: string; authorValueFields: number[] }
}

const maxRows = 1_048_576
const maxColumns = 16_384

/** Project each independent report into a private worksheet for the XLSX PivotChart relationship. */
export function workbookWithNativePivotCharts(workbook: WorkbookModel): WorkbookModel {
  if (!workbook.charts?.some(chart => chart.ownedPivot || chart.pivotTableId)) return workbook
  const sheets = [...workbook.sheets], pivotTables = [...(workbook.pivotTables ?? [])]
  const output: WorkbookModel = { ...workbook, sheets, pivotTables }
  const names = new Set(sheets.map(sheet => sheet.name.toLowerCase()))
  const ids = new Set([...sheets.map(sheet => sheet.id), ...pivotTables.map(report => report.id)])
  let next = 1
  output.charts = workbook.charts.map((chart): OfficePivotChart => {
    if (!chart.ownedPivot && !chart.pivotTableId) return chart
    if (chart.ownedPivot && chart.pivotTableId) throw new TypeError('独立透视图不能同时引用工作表透视表。')
    const owned = chart.ownedPivot !== undefined
    let key: string, helperName: string, helperId: string, reportId: string
    do {
      key = String(next++)
      helperName = owned ? `__ov_pivot_${key}` : `__ov_chart_pivot_${key}`
      helperId = `office-pivot-sheet-${key}`
      reportId = chart.pivotTableId ?? `office-pivot-report-${key}`
    } while (names.has(helperName.toLowerCase()) || ids.has(helperId) || owned && ids.has(reportId))
    names.add(helperName.toLowerCase())
    ids.add(helperId)
    ids.add(reportId)
    const helper = { ...createBlankSheet(helperName), id: helperId, visible: false, metadata: { hiddenState: 'veryHidden' } }
    helper.cells['0:0'] = createCell(0, 0, owned ? `office-studio:owned-pivot:v1:${key}` : `office-studio:chart-helper:v1:${key}`)
    sheets.push(helper)
    let report = pivotTables.find(report => report.id === reportId)
    if (chart.ownedPivot) {
      const { generatedCellKeys: _cells, outputRange: _output, axisOutput: _axes, drillDownMap: _detail, ...seed } = chart.ownedPivot
      report = { ...seed, id: reportId, anchor: { ...seed.anchor, subUnitId: helperId, row: 2, col: 0 } }
      pivotTables.push(report)
      renderPivotTable(output, report)
      report.outputRange ??= { startRow: 2, startCol: 0, endRow: 2, endCol: 0 }
    }
    if (!report) throw new Error('透视图关联的工作表透视表不存在。')
    if (!report.outputRange) {
      const { row, col } = report.anchor
      report = { ...report, outputRange: { startRow: row, endRow: row, startCol: col, endCol: col } }
      const index = pivotTables.findIndex(item => item.id === reportId)
      pivotTables[index] = report
    }
    const worksheet = sheets.find(sheet => sheet.id === report.anchor.subUnitId)
    if (!worksheet) throw new Error('透视图显示来源工作表不存在。')
    const data = readPivotChartSource(output, reportId, false, true)
    const values = !chart.valueFields.length || data.syntheticValues && chart.valueFields.includes(0) ? data.valueFields : chart.valueFields
    const fieldCount = Math.max(2, data.fields.length, chart.categoryField + 1, ...values.map(field => field + 1))
    const recordCount = Math.max(1, data.records.length)
    if (fieldCount > maxColumns || recordCount >= maxRows) throw new RangeError('独立透视图数据超出 XLSX 工作表边界。')
    const right = owned ? report.outputRange!.endCol + 2 : 2
    const startRow = right + fieldCount <= maxColumns ? 0 : owned ? report.outputRange!.endRow + 2 : 2
    const startCol = right + fieldCount <= maxColumns ? right : 0
    if (startRow + recordCount >= maxRows) throw new RangeError('独立透视表和图表的数据区域无法共同写入 XLSX 工作表。')
    for (let col = 0; col < fieldCount; col++) helper.cells[`${startRow}:${startCol + col}`] =
      createCell(startRow, startCol + col, data.fields[col] ?? null)
    for (const [index, record] of data.records.entries()) {
      const row = startRow + index + 1
      for (const [column, value] of record.entries()) {
        const source = data.worksheetCells?.[index]?.[column]
        if (value === null && !source) continue
        const col = startCol + column
        const cell = createCell(row, col, value)
        if (source) {
          const reference = `'${worksheet.name.replaceAll("'", "''")}'!` + pivotRangeAddress({
            startRow: source.row, endRow: source.row, startCol: source.col, endCol: source.col,
          })
          cell.formula = `=IF(ISBLANK(${reference}),${typeof value === 'string' ? '""' : 'NA()'},${reference})`
        }
        helper.cells[`${row}:${col}`] = cell
      }
    }
    const range = { startRow, endRow: startRow + recordCount, startCol, endCol: startCol + fieldCount - 1 }
    helper.rowCount = Math.max(helper.rowCount ?? 1_048_576, range.endRow + 1, owned ? report.outputRange!.endRow + 1 : 0)
    helper.columnCount = Math.max(helper.columnCount ?? 16_384, range.endCol + 1, owned ? report.outputRange!.endCol + 1 : 0)
    const owner = { helperSheetName: helperName, key, authorValueFields: chart.valueFields }
    return { ...chart, pivotTableId: reportId, valueFields: values, source: { sheetId: helperId, range, orientation: 'columns' },
      ...(owned ? { officeOwnedPivot: owner } : { officePivotProjection: owner }) }
  })
  return output
}
