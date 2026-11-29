import type { OfficeStudio } from './office-studio'
import type { Disposable } from './events'
import type { DocumentModel } from '../domain/model'
import type { DocumentDrawingHost } from '../domain/document-shapes'
import type { DocumentSelection } from '../features/document/model/document-model'
import type { DocumentInputSession } from '../features/document/model/document-input-session'

export const DOCUMENT_SHAPE_UI_COMMANDS = {
  insert: 'doc.command.menu-insert-shape', objects: 'doc.operation.open-shape-object-list-panel',
  format: 'doc.operation.open-doc-shape-format-panel', closeFormat: 'doc.operation.close-doc-shape-format-panel',
  text: 'doc.operation.edit-shape-text', floating: 'doc.operation.toggle-shape-floating-toolbar',
  quick: 'doc.operation.apply-shape-quick-style', changeType: 'doc.operation.update-shape-type',
  textPatch: 'doc.operation.update-shape-text', smartArt: 'doc.operation.edit-smart-art',
} as const
export interface DocumentShapeUiRequest {
  kind: 'picker' | 'format' | 'objects' | 'text' | 'toggle-toolbar' | 'smart-art'
  unitId: string; shapeId?: string; close?: boolean; source: DocumentModel
  revision: number; historyGeneration: number; selection: DocumentSelection
  host?: DocumentDrawingHost; inputSession?: DocumentInputSession
}
const editors = new WeakMap<OfficeStudio, Map<string, (request: DocumentShapeUiRequest) => boolean>>()
export function bindDocumentShapeEditor(api: OfficeStudio, unitId: string, open: (request: DocumentShapeUiRequest) => boolean): Disposable {
  const units = editors.get(api) ?? new Map<string, (request: DocumentShapeUiRequest) => boolean>(); editors.set(api, units); units.set(unitId, open)
  return { dispose() { if (units.get(unitId) === open) units.delete(unitId); if (!units.size && editors.get(api) === units) editors.delete(api) } }
}
export function requestDocumentShapeEditor(api: OfficeStudio, request: DocumentShapeUiRequest): boolean { return editors.get(api)?.get(request.unitId)?.(request) ?? false }
export function getDocumentShapeEditorOwner(api: OfficeStudio, unitId: string): unknown { return editors.get(api)?.get(unitId) }
export function clearDocumentShapeEditors(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) editors.delete(api)
  else { const units = editors.get(api); units?.delete(unitId); if (!units?.size) editors.delete(api) }
}
