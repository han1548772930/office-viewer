import type { OfficeStudio } from '../../api/office-studio.ts'
import type { SlicerCommandContext } from '../../api/slicer-command-context.ts'
import type { SlicerCacheModel, SlicerModel, WorkbookModel } from '../../domain/model.ts'
import { getSlicerCache, SlicerConnectionError } from './slicer-connections.ts'
import { capturePivotTablePanelOwner, readPivotTablePanelWorkbook, type PivotTablePanelHostContext,
  type PivotTablePanelOwner } from '../pivot/services/pivot-table-panel-host.ts'
import { assertSlicerSourceReadPermission, assertSlicerViewPermission } from './slicer-permissions.ts'
import type { SlicerPanelTarget } from './slicer-panel-state.ts'

export type SlicerPanelHost = OfficeStudio | PivotTablePanelHostContext
export type SlicerPanelOwner = PivotTablePanelOwner & { target: SlicerPanelTarget; host: SlicerPanelHost }

export function slicerPanelHostContext(host: SlicerPanelHost, target: SlicerPanelTarget): PivotTablePanelHostContext {
  if ('getWorkbookModel' in host) return { studio: () => host, workbookId: () => target.workbookId,
    sheetId: () => target.sheetId, active: () => !host.isDisposed, standalone: () => undefined }
  return host
}
export function readSlicerPanelWorkbook(host: SlicerPanelHost, target: SlicerPanelTarget) {
  return readPivotTablePanelWorkbook(slicerPanelHostContext(host, target))
}

/** A panel owns one real host/revision/navigation lease and its in-flight aborts. */
export function captureSlicerPanelOwner(host: SlicerPanelHost, target: SlicerPanelTarget, expectedRevision?: number): SlicerPanelOwner {
  const owner = capturePivotTablePanelOwner(slicerPanelHostContext(host, target))
  if (owner.unitId !== target.workbookId || owner.sheetId !== target.sheetId
    || expectedRevision !== undefined && owner.revision !== expectedRevision) {
    owner.revoke()
    throw new Error('切片器目标、内容或历史已更改，请重新读取。')
  }
  return { ...owner, host, target: { ...target } }
}
export function slicerPanelOwnerCurrent(owner: SlicerPanelOwner, published = false): boolean { return owner.current(published) }
export function slicerPanelOwnerContext(owner: SlicerPanelOwner): SlicerCommandContext { return owner.context() }

/** Same retained identity as the Facade; missing live sources do not erase author settings. */
export function readSlicerPanelRetainedCache(workbook: WorkbookModel, view: SlicerModel): SlicerCacheModel | undefined {
  if (view.cacheId) return workbook.slicerCaches?.find(cache => cache.id === view.cacheId && cache.unitId === workbook.id && cache.type === view.type
    && (cache.source.kind === 'table' ? cache.source.columnId : cache.source.sourceFieldId) === view.sourceFieldId)
  try { return getSlicerCache(workbook, view) }
  catch (error) { if (error instanceof SlicerConnectionError) return undefined; throw error }
}

/** Retained settings/date state need the view; live member reads also need the source. */
export function readSlicerPanelControl(owner: SlicerPanelOwner, id: string, type?: SlicerModel['type'], source = true) {
  owner.assertCurrent()
  const workbook = owner.getWorkbook(), view = workbook.slicers?.find(view => view.id === id && view.hostSheetId === owner.sheetId)
  if (!view || type !== undefined && view.type !== type) throw new Error('所选切片器或时间线已删除、类型改变或移到其他工作表。')
  assertSlicerViewPermission(workbook, view, owner.userId, false)
  if (source) assertSlicerSourceReadPermission(workbook, view, owner.userId)
  owner.assertCurrent()
  return { workbook, view }
}
