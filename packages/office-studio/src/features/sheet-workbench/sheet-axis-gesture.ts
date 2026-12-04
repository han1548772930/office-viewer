/** Optional guards shared by pointer gestures, menu commands and programmatic edits. */
export interface SheetAxisCommandOwner {
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedUserId?: string
  host?: 'workbench'
}

export function sheetAxisCommandOwner(input: Record<string, unknown>): SheetAxisCommandOwner {
  const result: SheetAxisCommandOwner = {}
  for (const key of ['expectedRevision', 'expectedHistoryGeneration'] as const) {
    const value = input[key]
    if (value === undefined) continue
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) throw new TypeError('工作簿版本或历史标识无效。')
    result[key] = value
  }
  if (input.expectedUserId !== undefined) {
    if (typeof input.expectedUserId !== 'string' || !input.expectedUserId.trim()) throw new TypeError('行列操作用户标识无效。')
    result.expectedUserId = input.expectedUserId
  }
  if (input.host !== undefined) {
    if (input.host !== 'workbench') throw new TypeError('行列操作宿主无效。')
    result.host = input.host
  }
  return result
}

export function assertSheetAxisCommandOwner(input: SheetAxisCommandOwner, current: SheetAxisCommandOwner): void {
  if (input.expectedRevision !== undefined && input.expectedRevision !== current.expectedRevision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== current.expectedHistoryGeneration
    || input.expectedUserId !== undefined && input.expectedUserId !== current.expectedUserId) {
    throw new Error('工作簿内容、历史或用户已更改，请重新操作。')
  }
}
