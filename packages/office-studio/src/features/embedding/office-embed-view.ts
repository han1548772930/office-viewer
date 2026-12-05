import { shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { OfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import type { OfficeEmbeddedView } from '../collaboration/office-server-plugin'
import { downloadOfficeBytes, officeDownloadName } from '../../services/exportService'
import { OFFICE_EXPORT_COMMANDS, type OfficeExportCommandInput } from '../../api/office-export-commands'
import type { ExportOutcome } from '../../parser/export-contracts'
import { historyDefaultWorksheetId } from '../history/office-history-access'
import { readOfficeEmbedResource } from './office-embed-model'
import { captureOfficeEmbedSnapshot, officeEmbedRuntimeFor } from './office-embed-runtime'

/** A local reference has the same live model and content history as its root.
 * The disposable UI context owns only panels, inputs and navigation defaults. */
export async function openLocalOfficeEmbedding(studio: OfficeStudio, hostUnitId: string,
  anchor: OfficeEmbeddedAnchor, signal?: AbortSignal): Promise<OfficeEmbeddedView> {
  signal?.throwIfAborted()
  const authority = studio.authority, runtime = officeEmbedRuntimeFor(authority)
  const lease = await runtime.acquireView(hostUnitId, anchor.embeddingId, signal)
  let context: OfficeStudio | undefined
  let closed = false
  const mode = shallowRef(anchor.interaction ?? 'interactive')
  const subscriptions: Array<() => void> = []
  const close = () => {
    if (closed) return
    closed = true
    for (const stop of subscriptions.splice(0)) stop()
    lease.dispose(); context?.dispose()
    signal?.removeEventListener('abort', close)
  }
  signal?.addEventListener('abort', close, { once: true })
  try {
    signal?.throwIfAborted()
    context = authority.createWorkbenchContext(lease.unitId, { readOnly: () => mode.value === 'readonly' || !lease.active.value })
    const child = context, workbook = child.getWorkbookModel(lease.unitId), kind = workbook ? 'workbook' : 'document'
    const refreshTarget = () => {
      const host = authority.getWorkbookModel(hostUnitId) ?? authority.getDocumentModel(hostUnitId)
      const descriptor = host && readOfficeEmbedResource(host).embeds[anchor.embeddingId]
      if (!descriptor || descriptor.lifecycle === 'soft-deleted') { close(); return }
      mode.value = descriptor.mode ?? 'interactive'
      const model = child.getWorkbookModel(lease.unitId)
      if (model) {
        const sheetId = historyDefaultWorksheetId(model, child.currentUserId, descriptor.displayTarget?.subUnitId)
        if (!sheetId) { close(); return }
        child.setSelection(model.id!, sheetId, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
      }
    }
    refreshTarget()
    subscriptions.push(watch(() => lease.active.value, active => { if (!active) close() }, { flush: 'sync' }))
    let target = anchor.displayTarget?.subUnitId
    const changed = authority.events.addEvent('ContentChanged', event => {
      if (event.unitId !== hostUnitId || closed) return
      const host = authority.getWorkbookModel(hostUnitId) ?? authority.getDocumentModel(hostUnitId)
      const descriptor = host && readOfficeEmbedResource(host).embeds[anchor.embeddingId]
      mode.value = descriptor?.mode ?? 'interactive'
      if (descriptor?.displayTarget?.subUnitId !== target) { target = descriptor?.displayTarget?.subUnitId; refreshTarget() }
    })
    subscriptions.push(() => changed.dispose())
    return { parentId: hostUnitId, embedding: { embeddingId: anchor.embeddingId, childId: lease.unitId, mode: 'reference' },
      mode: 'reference', studio: child, kind, active: lease.active, dispose: close,
      save: () => saveLocalOfficeEmbedding(child, lease.unitId, () => lease.active.value) }
  } catch (error) { close(); throw error }
}

/** Capture the real child revision and savepoint, run the existing Worker/WASM
 * writer, and acknowledge only the version actually downloaded. */
export async function saveLocalOfficeEmbedding(studio: OfficeStudio, unitId: string, active: () => boolean): Promise<void> {
  const model = studio.getWorkbookModel(unitId) ?? studio.getDocumentModel(unitId)
  if (!model || !active()) throw new Error('嵌入来源已关闭。')
  const kind = model.kind, revision = kind === 'workbook' ? studio.getWorkbookRevision(unitId) : studio.getDocumentRevision(unitId)
  const history = studio.editor.history, savepoint = history.captureSavepoint(unitId)
  const userId = studio.currentUserId, captured = captureOfficeEmbedSnapshot(studio, model, 'export'), snapshot = captured.model
  const permissions = kind === 'workbook' ? studio.getWorkbookOutputPermissionGeneration(unitId) : studio.getDocumentOutputPermissionGeneration(unitId)
  const allowed = () => {
    if (kind === 'workbook') studio.assertCanExportWorkbook(unitId)
    else studio.assertCanExportDocument(unitId)
  }
  const current = () => {
    if (studio.isDisposed || !active() || studio.currentUserId !== userId || !captured.isCurrent()) return false
    const next = kind === 'workbook' ? studio.getWorkbookModel(unitId) : studio.getDocumentModel(unitId)
    return !!next && (kind === 'workbook' ? studio.getWorkbookRevision(unitId) : studio.getDocumentRevision(unitId)) === revision
      && history.units[unitId]?.revision === savepoint.revision && history.units[unitId]?.generation === savepoint.generation
      && (kind === 'workbook' ? studio.getWorkbookOutputPermissionGeneration(unitId) : studio.getDocumentOutputPermissionGeneration(unitId)) === permissions
  }
  allowed()
  const result = await studio.executeCommand<OfficeExportCommandInput, ExportOutcome>(OFFICE_EXPORT_COMMANDS.model, {
    model: snapshot, options: { modelRevision: revision, isCurrent: current, chartThemes: studio.chartThemes,
      watermarkUser: { name: userId, uid: userId } },
  })
  if (!current()) throw new Error('子文档在写出期间已改变，请重新保存。')
  allowed()
  downloadOfficeBytes(result.bytes, officeDownloadName(model, kind), kind)
  if (result.warnings.length) throw new Error('文件副本已下载；' + result.warnings.map(warning => warning.message).join('；'))
  if (!studio.editor.markSaved({ ...savepoint, kind })) throw new Error('保存副本的历史版本已失效。')
}
