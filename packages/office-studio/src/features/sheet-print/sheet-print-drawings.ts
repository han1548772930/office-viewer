import type { WorkbookModel } from '../../domain/model.ts'
import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import { drawingRefKey } from '../drawing-groups/index.ts'

/** Print axes can include rows hidden in the editor. Keep inherited visibility
 * independent of the editor's availability flag and project anchors on print axes. */
export function sheetPrintVisibility(workbook: WorkbookModel, sheetId: string) {
  const sheet = workbook.sheets.find(item => item.id === sheetId)
  const groups = new Map(sheet?.drawingState?.groups.map(group => [group.id, group]))
  const pending = [...groups.values()].filter(group => group.visible === false)
  const hidden = new Set<string>()
  for (const group of pending) for (const ref of group.members) {
    const key = drawingRefKey(ref)
    if (hidden.has(key)) continue
    hidden.add(key)
    const nested = ref.kind === 'group' && groups.get(ref.id)
    if (nested) pending.push(nested)
  }
  return (kind: SheetDrawingRef['kind'], author: { id: string; visible?: boolean }) =>
    author.visible !== false && !hidden.has(drawingRefKey({ kind, id: author.id }))
}
export function printableFrame(frame: { width: number; height: number }): boolean {
  return frame.width > 0 && frame.height > 0
}
