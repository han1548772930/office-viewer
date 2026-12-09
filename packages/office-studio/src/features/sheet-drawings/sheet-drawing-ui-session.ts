import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'

export interface SheetDrawingUiState {
  host: object | null | undefined
  owner?: object
  lifetime: number
  unitId?: string
  sheetId: string
  sheet: object
  userId: string
  revision?: number
  historyGeneration?: number
  selection: readonly SheetDrawingRef[]
  imageIds: readonly string[]
  active: boolean
  blocked: boolean
}

const selectionKey = (refs: readonly SheetDrawingRef[]) => JSON.stringify(refs.map(ref => [ref.kind, ref.id]).sort())

/** A popup command belongs to the object selection that opened it. */
export function captureSheetDrawingUiSession(read: () => SheetDrawingUiState) {
  const initial = read(), selection = initial.selection.map(ref => ({ ...ref })), imageIds = [...initial.imageIds],
    refs = selectionKey(selection), images = JSON.stringify(imageIds)
  let retired = false
  function sameTarget(current: SheetDrawingUiState): boolean {
    return initial.active && !initial.blocked && !!initial.host && current.active && !current.blocked
      && current.host === initial.host && current.owner === initial.owner && current.lifetime === initial.lifetime && current.unitId === initial.unitId
      && current.sheetId === initial.sheetId && current.userId === initial.userId && current.historyGeneration === initial.historyGeneration
  }
  return {
    unitId: initial.unitId, sheetId: initial.sheetId, userId: initial.userId, revision: initial.revision,
    historyGeneration: initial.historyGeneration, selection, imageIds,
    targetCurrent() {
      const current = read()
      return !retired && sameTarget(current) && current.sheet === initial.sheet && current.revision === initial.revision
    },
    current() {
      const current = read()
      return !retired && sameTarget(current) && current.sheet === initial.sheet && current.revision === initial.revision
        && selectionKey(current.selection) === refs && JSON.stringify(current.imageIds) === images
    },
    canRestoreFocus() {
      const current = read()
      return sameTarget(current) && (current.revision === initial.revision
        || initial.revision !== undefined && current.revision === initial.revision + 1)
        && selectionKey(current.selection) === refs && JSON.stringify(current.imageIds) === images
    },
    retire() { retired = true },
  }
}

export type SheetDrawingUiSession = ReturnType<typeof captureSheetDrawingUiSession>
