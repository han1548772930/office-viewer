import { applyPivotCalculation, calculatePivotReport } from '../../src/features/pivot/services/pivot-engine.ts'

/** Steady-state invariance tests start with current worksheet and owned-chart report output.
 * Cold report admission and asynchronous preparation have separate contracts. */
export function preparePivotFixtureReports(workbook) {
  for (const report of workbook.pivotTables ?? []) {
    applyPivotCalculation(workbook, report, calculatePivotReport(workbook, report, {}), 'worksheet')
  }
  for (const chart of workbook.charts ?? []) if (chart.ownedPivot) {
    applyPivotCalculation(workbook, chart.ownedPivot, calculatePivotReport(workbook, chart.ownedPivot, {}), 'data-only')
  }
}
