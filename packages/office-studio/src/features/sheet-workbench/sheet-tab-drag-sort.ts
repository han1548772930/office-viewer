/** Map a visible-tab drop back to the persisted order, including hidden and inaccessible sheets. */
export function sheetTabDropOrder(sheetOrder: readonly string[], visibleSheetIds: readonly string[], sourceId: string,
  targetId: string, after: boolean): number | undefined {
  const source = visibleSheetIds.indexOf(sourceId), target = visibleSheetIds.indexOf(targetId)
  if (source < 0 || target < 0 || !sheetOrder.includes(sourceId) || !sheetOrder.includes(targetId)) return undefined
  if (source === target) return sheetOrder.indexOf(sourceId)
  const visibleIndex = target + (source < target ? after ? 0 : -1 : after ? 1 : 0)
  const id = visibleSheetIds[visibleIndex]
  return id === undefined ? undefined : sheetOrder.indexOf(id)
}

export interface SheetTabLayoutItem { id: string; left: number; width: number }
export interface SheetTabDragSort { targetIndex: number; offsets: number[] }

/** Univer 1.6.3 compares the moved leading/trailing edge with adjacent midlines. */
export function sheetTabDragSort(items: readonly SheetTabLayoutItem[], source: number, offset: number): SheetTabDragSort {
  const offsets = items.map(() => 0), item = items[source]
  if (!Number.isSafeInteger(source) || !item || !Number.isFinite(offset)
    || items.some(item => !Number.isFinite(item.left) || !Number.isFinite(item.width) || item.width <= 0)) return { targetIndex: source, offsets }
  offsets[source] = offset
  let targetIndex = source
  if (offset > 0) {
    for (let index = source + 1; index < items.length; index++) {
      const next = items[index]!
      if (item.left + offset + item.width > next.left + next.width / 2) { offsets[index] = -item.width; targetIndex = index }
    }
  } else if (offset < 0) {
    for (let index = source - 1; index >= 0; index--) {
      const next = items[index]!
      if (item.left + offset < next.left + next.width / 2) { offsets[index] = item.width; targetIndex = index }
    }
  }
  return { targetIndex, offsets }
}

export function sheetTabDragTargetOrder(sheetOrder: readonly string[], visibleSheetIds: readonly string[], targetIndex: number): number | undefined {
  if (!Number.isSafeInteger(targetIndex) || targetIndex < 0 || targetIndex >= visibleSheetIds.length) return undefined
  const order = sheetOrder.indexOf(visibleSheetIds[targetIndex]!)
  return order < 0 ? undefined : order
}
