import type { OfficeStudio } from './office-studio'
import type { Disposable } from './events'
import type { DocumentModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { resolveDocumentHyperlinkOperation, type DocumentHyperlinkOperation, type DocumentHyperlinkOperationTarget } from './document-public-body'

export const DOCUMENT_HYPERLINK_OPERATIONS = ['doc.operation.show-hyper-link-edit-popup', 'doc.operation.toggle-hyper-link-info-popup', 'doc.operation.click-hyper-link'] as const
export interface DocumentHyperlinkOperationRequest {
  id: DocumentHyperlinkOperation; unitId: string; source: DocumentModel; params: unknown; target: DocumentHyperlinkOperationTarget
  revision: number; historyGeneration: number; inputGeneration?: number; userId: string
}
export interface DocumentHyperlinkEditor {
  execute(request: DocumentHyperlinkOperationRequest): boolean
  hideInfo(force?: boolean): boolean
}
const editors = new WeakMap<OfficeStudio, Map<string, DocumentHyperlinkEditor>>()

/** Fixed popup DTOs address edit through link.unitId; info/click use unitId. */
export function resolveDocumentHyperlinkOperationUnitId(api: OfficeStudio, id: DocumentHyperlinkOperation, params: unknown): string | undefined {
  if (params === undefined) return api.activeDocumentId ?? undefined
  if (!params || typeof params !== 'object' || Array.isArray(params)) return undefined
  const link = id === 'doc.operation.show-hyper-link-edit-popup' ? Reflect.get(params, 'link') : undefined
  if (link !== undefined && (!link || typeof link !== 'object' || Array.isArray(link))) return undefined
  const explicit = Reflect.get(link ?? params, 'unitId')
  if (explicit === undefined) return api.activeDocumentId ?? undefined
  return typeof explicit === 'string' && explicit.trim() === explicit && !!explicit ? explicit : undefined
}

export function getDocumentHyperlinkEditorOwner(api: OfficeStudio, unitId: string): DocumentHyperlinkEditor | undefined {
  return editors.get(api)?.get(unitId)
}

export function bindDocumentHyperlinkEditor(api: OfficeStudio, unitId: string, editor: DocumentHyperlinkEditor): Disposable {
  if (!api.getDocumentModel(unitId) || !editor || typeof editor.execute !== 'function' || typeof editor.hideInfo !== 'function') throw new TypeError('链接编辑器目标无效。')
  let units = editors.get(api)
  if (!units) { units = new Map(); editors.set(api, units) }
  const owner: DocumentHyperlinkEditor = { execute: request => editor.execute(request), hideInfo: force => editor.hideInfo(force) }
  units.get(unitId)?.hideInfo(true); units.set(unitId, owner)
  return { dispose: () => {
    if (editors.get(api)?.get(unitId) !== owner) return
    units!.delete(unitId)
    if (!units!.size) editors.delete(api)
    owner.hideInfo(true)
  } }
}
export function disposeDocumentHyperlinkEditors(api: OfficeStudio, unitId?: string): void {
  const units = editors.get(api)
  if (!units) return
  const owners = unitId === undefined ? [...units.values()] : [units.get(unitId)].filter((owner): owner is DocumentHyperlinkEditor => !!owner)
  if (unitId === undefined) editors.delete(api)
  else { units.delete(unitId); if (!units.size) editors.delete(api) }
  for (const owner of owners) owner.hideInfo(true)
}

export function registerDocumentHyperlinkOperations(api: OfficeStudio): void {
  for (const id of DOCUMENT_HYPERLINK_OPERATIONS) api.registerCommand<unknown, boolean>(id, params => {
    if (id === 'doc.operation.toggle-hyper-link-info-popup' && params === undefined) {
      for (const editor of editors.get(api)?.values() ?? []) editor.hideInfo(false)
      return true
    }
    const unitId = resolveDocumentHyperlinkOperationUnitId(api, id, params)
    if (typeof unitId !== 'string') return false
    const source = api.getDocumentModel(unitId)
    if (!source || api.isDisposed) return false
    const owner = getDocumentHyperlinkEditorOwner(api, unitId)
    const revision = api.getDocumentRevision(unitId), historyGeneration = api.editor.history.captureSavepoint(unitId).generation,
      inputGeneration = api.getDocumentInputState(unitId)?.generation, userId = api.currentUserId, activeId = api.activeDocumentId, activeKind = api.editor.state.activeKind
    const target = resolveDocumentHyperlinkOperation(source, id, params, { documentId: unitId, userId, permissionAdminUserId: api.permissionAdminUserId })
    if (!target || api.getDocumentModel(unitId) !== source || api.getDocumentRevision(unitId) !== revision
      || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration || api.getDocumentInputState(unitId)?.generation !== inputGeneration
      || api.currentUserId !== userId || api.activeDocumentId !== activeId || api.editor.state.activeKind !== activeKind
      || getDocumentHyperlinkEditorOwner(api, unitId) !== owner) return false
    return owner?.execute({ id, unitId, source, params: params === undefined ? undefined : cloneModel(params), target,
      revision, historyGeneration, inputGeneration, userId }) ?? false
  })
}
