import type { SheetRangeAsyncOptions } from './sheet-range-worker-plan.ts'

export interface SheetRangeAsyncCommandInput extends SheetRangeAsyncOptions {
  expectedRevision?: number
  expectedHistoryGeneration?: number
  host?: { unitId: string; sheetId: string }
}
