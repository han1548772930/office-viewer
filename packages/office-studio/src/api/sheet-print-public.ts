import type { SheetPrintLayoutConfig, SheetPrintRenderConfig } from '../domain/sheet-print.ts'
import type { CellRange } from '../domain/model.ts'
import { normalizeSheetPrintLayout } from '../features/sheet-print/sheet-print-model.ts'

/** Infinity is a JS public API value; persisted/model configuration uses null. */
export interface PublicSheetPrintRange { startRow: number; endRow: number; startColumn: number; endColumn: number }
export type PublicSheetPrintTarget = string | { id: string; range: PublicSheetPrintRange }
export interface PublicSheetPrintLayoutConfig extends Omit<SheetPrintLayoutConfig, 'maxRowsEachPage' | 'maxColumnsEachPage' | 'subUnitIds'> {
  subUnitIds: PublicSheetPrintTarget[]
  maxRowsEachPage: number; maxColumnsEachPage: number
}
export interface PublicSheetPrintLayoutInput extends Omit<Partial<SheetPrintLayoutConfig>, 'subUnitIds'> {
  subUnitIds?: Array<string | { id: string; range: PublicSheetPrintRange | CellRange }>
}
export type PublicSheetPrintRenderConfig = Partial<SheetPrintRenderConfig>
export function sheetPrintPublicLayoutConfig(value: SheetPrintLayoutConfig): PublicSheetPrintLayoutConfig {
  const config = normalizeSheetPrintLayout(value)
  return { ...config, subUnitIds: config.subUnitIds.map(target => typeof target === 'string' ? target : { id: target.id, range: {
    startRow: target.range.startRow, endRow: target.range.endRow, startColumn: target.range.startCol, endColumn: target.range.endCol,
  } }), maxRowsEachPage: config.maxRowsEachPage ?? Infinity, maxColumnsEachPage: config.maxColumnsEachPage ?? Infinity }
}
