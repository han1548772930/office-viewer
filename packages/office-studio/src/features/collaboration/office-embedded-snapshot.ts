import { shallowRef } from 'vue'
import { createEmbeddedOfficeStudio, type OfficeStudio } from '../../api/office-studio'
import { readOfficeEmbeddedSnapshot } from '../../domain/office-embedded-snapshot'
import type { OfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import { resolveDocumentPermission } from '../document/permissions/document-permissions'
import { canViewWorksheetProtection } from '../sheet-protection/range-protection'
import type { OfficeEmbeddedView } from './office-server-plugin'

export function canViewStoredOfficeEmbedding(studio: OfficeStudio, unitId: string): boolean {
  const document = studio.getDocumentModel(unitId)
  if (document) return resolveDocumentPermission(document.permissionRules ?? [], {
    documentId: unitId, userId: studio.currentUserId, permissionAdminUserId: studio.permissionAdminUserId,
  }, 'view').allowed
  const workbook = studio.getWorkbookModel(unitId)
  const sheet = workbook?.sheets.find(sheet => sheet.id === workbook.activeSheetId)
  return !!sheet && canViewWorksheetProtection(sheet, studio.currentUserId)
}

export function canCopyStoredOfficeEmbedding(studio: OfficeStudio, unitId: string): boolean {
  try { studio.assertCanCopyContent(unitId) } catch { return false }
  const document = studio.getDocumentModel(unitId)
  return !document || resolveDocumentPermission(document.permissionRules ?? [], {
    documentId: unitId, userId: studio.currentUserId,
  }, 'copy').allowed
}

/** The parent already owns this copy; opening it never reconnects the source. */
export async function openStoredOfficeEmbedding(studio: OfficeStudio, unitId: string,
  anchor: OfficeEmbeddedAnchor, signal?: AbortSignal): Promise<OfficeEmbeddedView> {
  signal?.throwIfAborted()
  const snapshot = readOfficeEmbeddedSnapshot(anchor.snapshot, anchor.childId)
  if (!snapshot || !canViewStoredOfficeEmbedding(studio, unitId)) throw new Error('当前无法查看嵌入快照。')
  const child = createEmbeddedOfficeStudio(studio)
  const active = shallowRef(true)
  const dispose = () => {
    if (!active.value) return
    active.value = false
    signal?.removeEventListener('abort', dispose)
    child.dispose()
  }
  signal?.addEventListener('abort', dispose, { once: true })
  try {
    const model = snapshot.model.kind === 'workbook'
      ? await child.createWorkbookAsync({ ...snapshot.model, kind: 'workbook' })
      : await child.createDocumentAsync({ ...snapshot.model, kind: 'document' })
    signal?.throwIfAborted()
    if (!active.value || !canViewStoredOfficeEmbedding(studio, unitId)) throw new Error('嵌入快照的宿主已关闭或无法查看。')
    return { mode: 'snapshot', parentId: unitId, active, model, revision: snapshot.revision,
      embedding: { embeddingId: anchor.embeddingId, childId: anchor.childId, mode: 'snapshot', childRevision: snapshot.revision }, dispose }
  } catch (reason) { dispose(); throw reason }
}
