export const SHEET_ZOOM_COMMANDS = {
  change: 'sheet.command.change-zoom-ratio', set: 'sheet.command.set-zoom-ratio',
  fromToolbar: 'sheet.command.set-zoom-ratio-from-toolbar', operation: 'sheet.operation.set-zoom-ratio',
} as const

export { MIN_ZOOM_RATIO as SHEET_MIN_ZOOM_RATIO, MAX_ZOOM_RATIO as SHEET_MAX_ZOOM_RATIO,
  normalizeViewZoomRatio as normalizeSheetZoomRatio, viewWheelZoomRatio as sheetWheelZoomRatio } from './view-zoom.ts'

export function sheetZoomPercent(ratio: number): number { return Math.round(ratio * 100_000_000) / 1_000_000 }
