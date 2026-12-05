export const SHEET_COPY_DASH_STEP = .6
export const SHEET_CARET_BLINK_ON = 500
export const SHEET_CARET_BLINK_OFF = 500
export function nextSheetCopyDashOffset(current: number): number { return current + SHEET_COPY_DASH_STEP > 160 ? 0 : current + SHEET_COPY_DASH_STEP }
