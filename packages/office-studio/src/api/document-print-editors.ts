import type { OfficeStudio } from './office-studio'
import type { DocumentPrintSettings } from '../features/document/printing/document-print-task'
import { resolveDocumentPermission } from '../features/document/permissions/document-permissions'
import { normalizeDocumentPrintSettings } from '../features/document/printing/document-print-task'

export interface DocumentPrintEditor { open(settings?: Partial<DocumentPrintSettings>): boolean; cancel?(): void }
export interface DocumentPrintEditorHandle { dispose(): void }
const editors = new WeakMap<OfficeStudio, Map<string, DocumentPrintEditor>>()
export function getDocumentPrintEditorOwner(api: OfficeStudio, unitId: string): DocumentPrintEditor | undefined { return editors.get(api)?.get(unitId) }
export function bindDocumentPrintEditor(api: OfficeStudio, unitId: string, editor: DocumentPrintEditor): DocumentPrintEditorHandle {
  if (!api.getDocumentModel(unitId)) throw new RangeError('打印编辑器的目标文档不存在。')
  const owners = editors.get(api) ?? new Map<string, DocumentPrintEditor>()
  const previous = owners.get(unitId); owners.delete(unitId); previous?.cancel?.()
  owners.set(unitId, editor); editors.set(api, owners)
  return { dispose() { if (owners.get(unitId) === editor) { owners.delete(unitId); editor.cancel?.() } } }
}
export function requestDocumentPrintEditor(api: OfficeStudio, unitId: string, settings?: Partial<DocumentPrintSettings>): boolean {
  if (settings !== undefined) normalizeDocumentPrintSettings(settings)
  const copied = settings === undefined ? undefined : { ...settings }
  const model = api.getDocumentModel(unitId), editor = editors.get(api)?.get(unitId)
  if (!model || !editor || api.isDisposed || api.activeDocumentId !== unitId || api.editor.state.activeKind !== 'document') return false
  const context = { documentId: unitId, userId: api.currentUserId, permissionAdminUserId: api.permissionAdminUserId }
  return resolveDocumentPermission(model.permissionRules ?? [], context, 'view').allowed && resolveDocumentPermission(model.permissionRules ?? [], context, 'print').allowed && editor.open(copied)
}
export function clearDocumentPrintEditors(api: OfficeStudio, unitId?: string): void {
  const owners = editors.get(api)
  if (!owners) return
  const targets = unitId === undefined ? [...owners] : owners.has(unitId) ? [[unitId, owners.get(unitId)!] as const] : []
  const failures: unknown[] = []
  for (const [id, editor] of targets) { owners.delete(id); try { editor.cancel?.() } catch (error) { failures.push(error) } }
  if (!owners.size) editors.delete(api)
  if (failures.length) throw new AggregateError(failures, '文档打印编辑器释放失败。')
}
