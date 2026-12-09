import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import { captureSheetAxisCommandHost, type SheetAxisHostContext } from './sheet-axis-command-host.ts'

interface SheetDrawingEditHost extends SheetAxisHostContext {
  userId(): string
  finishEdit(): boolean
}

/** Finishing a cell draft may run consumer callbacks before a drawing action starts. */
export function finishSheetDrawingHostEdit(context: SheetDrawingEditHost, selection?: () => readonly SheetDrawingRef[]): boolean {
  const host = captureSheetAxisCommandHost(context), userId = context.userId(), refs = selection && JSON.stringify(selection()),
    studio = host.studio, unitId = host.view.id
  if (!host.sameTarget()) return false
  const generation = studio && unitId ? studio.editor.history.captureSavepoint(unitId).generation : undefined
  if (!context.finishEdit() || !host.sameTarget() || context.userId() !== userId
    || selection && JSON.stringify(selection()) !== refs) return false
  return !studio || !unitId || studio.editor.history.captureSavepoint(unitId).generation === generation
}
