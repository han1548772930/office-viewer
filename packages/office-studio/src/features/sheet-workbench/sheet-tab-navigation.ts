/** Fixed Univer SheetBarTabs clamps horizontal keyboard navigation at both ends. */
export function sheetTabNavigationIndex(count: number, current: number, key: string): number | undefined {
  if (!Number.isSafeInteger(count) || count <= 0 || !Number.isSafeInteger(current) || current < 0 || current >= count) return undefined
  if (key === 'ArrowRight') return Math.min(count - 1, current + 1)
  if (key === 'ArrowLeft') return Math.max(0, current - 1)
  if (key === 'Enter' || key === ' ') return current
  // Preserve the project's accepted Home/End aliases.
  if (key === 'Home') return 0
  if (key === 'End') return count - 1
  return undefined
}

export function snapshotSheetTabOwner(owner: unknown): unknown { return Array.isArray(owner) ? [...owner] : owner }
export function sameSheetTabOwner(first: unknown, second: unknown): boolean {
  return Array.isArray(first) && Array.isArray(second)
    ? first.length === second.length && first.every((value, index) => Object.is(value, second[index])) : Object.is(first, second)
}
