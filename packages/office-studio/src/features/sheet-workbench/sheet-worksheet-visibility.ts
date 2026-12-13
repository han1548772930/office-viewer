import type { SpreadsheetSheet } from '../../domain/model.ts'
import { readChartSheet } from '../charts/chart-sheet-model.ts'

export type WorksheetHiddenState = 0 | 1 | 2

export function worksheetHiddenState(sheet: Pick<SpreadsheetSheet, 'visible' | 'metadata'>): WorksheetHiddenState {
  const state = sheet.metadata?.hiddenState
  if (state === 2 || state === 'veryHidden') return 2
  if (state === 1 || state === 'hidden' || sheet.visible === false) return 1
  return 0
}

/** The grid picker operates on domain sheets before projection to ExcelSheetView. */
export function isVisibleSheetGrid(sheet: Pick<SpreadsheetSheet, 'visible' | 'metadata'>): boolean {
  return worksheetHiddenState(sheet) === 0 && !readChartSheet(sheet)
}
