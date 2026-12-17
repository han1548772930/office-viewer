import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentImageEntries } from '../images/document-image-model'
import { documentDrawingEffectiveProperties } from '../shapes/document-drawing-state'
import { permissionTargetsForImage, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'

/** Only independent block images own object focus. A Canvas hit inside a
 * text-bearing note may also address an inline image through its real run. */
export function documentNoteImageTarget(scoped: DocumentModel, permission: DocumentPermissionContext, imageId?: string, allowInline = false): string | undefined {
  const entries = documentImageEntries(scoped)
  const ids = new Set(entries.map(entry => entry.imageId))
  if (!entries.length || ids.size !== entries.length) return undefined
  const rules = scoped.permissionRules ?? []
  const roots = scoped.drawingState && new Set(scoped.drawingState.rootOrder.filter(ref => ref.kind === DocDrawingKind.Image).map(ref => ref.id))
  const properties = documentDrawingEffectiveProperties(scoped)
  for (const entry of entries) {
    if (entry.inline && !allowInline || !entry.imageId.trim() || roots && !roots.has(entry.imageId) || imageId !== undefined && entry.imageId !== imageId) continue
    const effective = properties.get('image:' + entry.imageId)
    if (effective?.visible === false || effective?.selectable === false
      || !resolveDocumentPermission(rules, permission, 'view', permissionTargetsForImage(scoped, entry.imageId)).allowed) continue
    return entry.imageId
  }
}
