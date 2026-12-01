import type { Ref } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { DocumentModel, WorkbookModel } from '../../domain/model'
import type { OfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import type { OfficeEmbeddedView } from '../collaboration/office-server-plugin'
import { officeServerPluginForUnit } from '../collaboration/office-server-plugin'
import { canViewStoredOfficeEmbedding, openStoredOfficeEmbedding } from '../collaboration/office-embedded-snapshot'
import { resolveDocumentPermission } from '../document/permissions/document-permissions'
import { historyDefaultWorksheetId } from '../history/office-history-access'
import { officeEmbedRuntimeFor } from '../embedding/office-embed-runtime'
import { sheetClipboardObjectAxes } from './sheet-clipboard-object-geometry'
import { GRID_HEADER_HEIGHT } from '../../rendering/spreadsheet/layout'
import { drawingAffineBounds } from '../../domain/drawing-affine'
import { createSheetDrawingScene } from '../sheet-drawings/sheet-drawing-host'

export interface SheetEmbeddingPreview {
  active: Readonly<Ref<boolean>>
  studio?: OfficeStudio
  unitId: string
  model?: DocumentModel | WorkbookModel
  revision?: number
  view?: OfficeEmbeddedView
  dispose(): void
}

export function sheetEmbeddingViewModel(view?: OfficeEmbeddedView): DocumentModel | WorkbookModel | undefined {
  if (!view?.active.value) return
  return view.mode === 'snapshot' ? view.model : view.kind === 'workbook'
    ? view.studio.getWorkbookModel(view.embedding.childId) : view.studio.getDocumentModel(view.embedding.childId)
}
export function sheetEmbeddingPreviewModel(preview?: SheetEmbeddingPreview): DocumentModel | WorkbookModel | undefined {
  if (!preview?.active.value) return
  return preview.view ? sheetEmbeddingViewModel(preview.view) : preview.studio
    ? preview.studio.getWorkbookModel(preview.unitId) ?? preview.studio.getDocumentModel(preview.unitId) : preview.model
}
export function sheetEmbeddingModelReadable(model: DocumentModel | WorkbookModel, anchor: OfficeEmbeddedAnchor, userId: string): boolean {
  return model.kind === 'workbook' ? !!historyDefaultWorksheetId(model, userId, anchor.displayTarget?.subUnitId)
    : resolveDocumentPermission(model.permissionRules ?? [], { documentId: model.id ?? '', userId }, 'view').allowed
}

/** Reuse the worksheet's real filtered/hidden axes and drawing projections. */
export function sheetEmbeddingWorksheetContentHeight(model: WorkbookModel, sheetId: string): number {
  const sheet = model.sheets.find(sheet => sheet.id === sheetId)
  if (!sheet) return 0
  const rowCount = sheet.rowCount ?? 1_048_576
  let lastRow = 0
  for (const cell of Object.values(sheet.cells)) {
    if (cell.row < rowCount) lastRow = Math.max(lastRow, cell.row)
  }
  for (const range of sheet.mergedRanges) lastRow = Math.max(lastRow, range.endRow)
  const axes = sheetClipboardObjectAxes(model, sheet)
  let height = axes.rows.offset(Math.min(rowCount, lastRow + 1))
  for (const object of createSheetDrawingScene(model, sheetId).objects) if (object.visible !== false && object.available !== false) {
    const bounds = drawingAffineBounds(object.geometry); height = Math.max(height, bounds.top + bounds.height)
  }
  return GRID_HEADER_HEIGHT + height
}

/** Source materialization does not mount a child Workbench or create another engine. */
export async function loadSheetEmbeddingPreview(studio: OfficeStudio, hostUnitId: string,
  anchor: OfficeEmbeddedAnchor, signal: AbortSignal): Promise<SheetEmbeddingPreview> {
  signal.throwIfAborted()
  if (!canViewStoredOfficeEmbedding(studio, hostUnitId)) throw new Error('当前无法查看嵌入宿主。')
  let result: SheetEmbeddingPreview
  if (anchor.snapshot) {
    const view = await openStoredOfficeEmbedding(studio, hostUnitId, anchor, signal)
    result = { unitId: anchor.childId, active: view.active, view, revision: anchor.snapshot.revision, dispose: () => view.dispose() }
  }
  else if (anchor.source) {
    // A preview is a reader too. Keep its lease so permission changes, provider
    // removal and host deletion revoke the Canvas even while the unit stays open.
    const lease = await officeEmbedRuntimeFor(studio).acquireView(hostUnitId, anchor.embeddingId, signal)
    result = { unitId: lease.unitId, active: lease.active, studio: studio.authority, dispose: () => lease.dispose() }
  } else {
    const plugin = officeServerPluginForUnit(studio, hostUnitId)
    if (!plugin) throw new Error('请连接宿主文档以加载嵌入预览。')
    const view = await plugin.openEmbedding(hostUnitId, anchor.embeddingId, signal, anchor.parentUnitId ?? hostUnitId, anchor.displayTarget)
    result = { unitId: view.embedding.childId, active: view.active, view, dispose: () => view.dispose() }
  }
  const model = sheetEmbeddingPreviewModel(result)
  if (signal.aborted || !model || !canViewStoredOfficeEmbedding(studio, hostUnitId)
    || !sheetEmbeddingModelReadable(model, anchor, studio.currentUserId)) {
    result.dispose(); signal.throwIfAborted(); throw new Error('当前无法查看嵌入来源。')
  }
  return result
}
