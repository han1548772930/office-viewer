import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'

export interface SheetShapeUiRequest {
  kind: 'picker' | 'format' | 'objects' | 'text' | 'toggle-toolbar'
  unitId: string; sheetId: string; shapeId?: string; close?: boolean
  expectedRevision: number; expectedHistoryGeneration: number
}
const editors = new WeakMap<OfficeStudio, Map<string, (request: SheetShapeUiRequest) => boolean>>()
export function getSheetShapeEditorOwner(api: OfficeStudio, unitId: string): ((request: SheetShapeUiRequest) => boolean) | undefined { return editors.get(api)?.get(unitId) }
export function bindSheetShapeEditor(api: OfficeStudio, unitId: string, open: (request: SheetShapeUiRequest) => boolean): Disposable {
  const units = editors.get(api) ?? new Map<string, (request: SheetShapeUiRequest) => boolean>(); editors.set(api, units); units.set(unitId, open)
  return { dispose() { if (units.get(unitId) === open) units.delete(unitId); if (!units.size && editors.get(api) === units) editors.delete(api) } }
}
export function requestSheetShapeEditor(api: OfficeStudio, request: SheetShapeUiRequest): boolean { return editors.get(api)?.get(request.unitId)?.(request) ?? false }
export function clearSheetShapeEditors(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) editors.delete(api)
  else { const units = editors.get(api); units?.delete(unitId); if (!units?.size) editors.delete(api) }
}
