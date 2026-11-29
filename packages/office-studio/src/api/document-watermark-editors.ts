import type { OfficeStudio } from './office-studio'
import { documentWatermarkRuleTargets } from '../features/document/watermark/document-watermark-permissions'
import { resolveDocumentPermission } from '../features/document/permissions/document-permissions'

export interface DocumentWatermarkEditor { open(): boolean; cancel?(): void }
export interface DocumentWatermarkEditorHandle { dispose(): void }
const editors = new WeakMap<OfficeStudio, Map<string, DocumentWatermarkEditor>>()

export function bindDocumentWatermarkEditor(api: OfficeStudio, unitId: string, editor: DocumentWatermarkEditor): DocumentWatermarkEditorHandle {
  if (!api.getDocumentModel(unitId)) throw new RangeError('水印编辑器的目标文档不存在。')
  const owners = editors.get(api) ?? new Map<string, DocumentWatermarkEditor>()
  const previous = owners.get(unitId); owners.delete(unitId); previous?.cancel?.()
  owners.set(unitId, editor); editors.set(api, owners)
  return { dispose: () => { if (owners.get(unitId) === editor) { owners.delete(unitId); editor.cancel?.() } } }
}
export function requestDocumentWatermarkEditor(api: OfficeStudio, unitId: string): boolean {
  const model = api.getDocumentModel(unitId), editor = editors.get(api)?.get(unitId)
  if (!model || !editor || api.activeDocumentId !== unitId || api.editor.state.activeKind !== 'document') return false
  const permission = resolveDocumentPermission(model.permissionRules ?? [], { documentId: unitId, userId: api.currentUserId,
    permissionAdminUserId: api.permissionAdminUserId }, 'view', (model.watermark?.rules ?? []).flatMap(rule => documentWatermarkRuleTargets(model, rule)))
  return permission.allowed && editor.open()
}
export function clearDocumentWatermarkEditors(api: OfficeStudio, unitId?: string): void {
  const owners = editors.get(api)
  if (!owners) return
  const targets = unitId === undefined ? [...owners] : owners.has(unitId) ? [[unitId, owners.get(unitId)!] as const] : []
  const failures: unknown[] = []
  for (const [id, editor] of targets) { owners.delete(id); try { editor.cancel?.() } catch (error) { failures.push(error) } }
  if (!owners.size) editors.delete(api)
  if (failures.length) throw new AggregateError(failures, '文档水印编辑器释放失败。')
}
