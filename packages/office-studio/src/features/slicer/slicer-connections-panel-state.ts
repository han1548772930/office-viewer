import { getSlicerCache, getSlicerConnections, getSlicerConnectionCandidates } from './slicer-connections.ts'
import { FOffice } from '../../api/facade'
import { canViewWorksheetProtection, canViewProtectedRanges } from '../sheet-protection/range-protection.ts'
import { sheetDrawingRefAffectedRanges } from '../sheet-drawings/sheet-drawing-host.ts'
import type { SheetSlicerConnections, SlicerConnectionCandidate } from '../../domain/model'
import { canConfigurePanelSlicer, SlicerPanelError, type SlicerPanelTarget } from './slicer-panel-state'
import { captureSlicerPanelOwner, readSlicerPanelControl, slicerPanelOwnerContext, slicerPanelOwnerCurrent, type SlicerPanelOwner, type SlicerPanelHost } from './slicer-panel-owner'

export interface SlicerConnectionOption extends SlicerConnectionCandidate { connected: boolean }
export interface SlicerConnectionsPanelSnapshot {
  owner: SlicerPanelOwner
  slicerId: string
  cacheId: string
  options: SlicerConnectionOption[]
  connections: SheetSlicerConnections
}

/** Length/quoting are preserved; report IDs containing separators cannot collide. */
export function slicerConnectionKey(candidate: Pick<SlicerConnectionCandidate, 'kind' | 'subUnitId' | 'id'>): string {
  return JSON.stringify([candidate.kind, candidate.subUnitId, candidate.id])
}

export function slicerConnectionKeys(connections: SheetSlicerConnections): string[] {
  return [
    ...connections.pivotTables.map(({ subUnitId, pivotTableId }) => slicerConnectionKey({ kind: 'pivotTable', subUnitId, id: pivotTableId })),
    ...(connections.ownedPivotCharts ?? []).map(({ subUnitId, pivotChartId }) => slicerConnectionKey({ kind: 'ownedPivotChart', subUnitId, id: pivotChartId })),
  ]
}

export function selectedSlicerConnections(options: readonly SlicerConnectionOption[], selectedKeys: readonly string[]): SheetSlicerConnections {
  if (!Array.isArray(selectedKeys) || selectedKeys.some(key => typeof key !== 'string')) throw new SlicerPanelError('INVALID_CONNECTION_SELECTION', '请选择有效的报表连接。')
  if (options.some(option => (option.kind !== 'pivotTable' && option.kind !== 'ownedPivotChart') || typeof option.subUnitId !== 'string' || !option.subUnitId
    || typeof option.id !== 'string' || !option.id)) throw new SlicerPanelError('INVALID_CONNECTION_TARGET', '报表连接类型或标识无效，请重新读取列表。')
  const known = new Map(options.map(option => [slicerConnectionKey(option), option])), selected = [...new Set(selectedKeys)]
  if (selected.some(key => !known.has(key))) throw new SlicerPanelError('STALE_CONNECTION_SELECTION', '报表来源已更改，请重新读取连接列表。')
  const chosen = selected.map(key => known.get(key)!)
  return {
    pivotTables: chosen.filter(option => option.kind === 'pivotTable').map(({ subUnitId, id }) => ({ subUnitId, pivotTableId: id })),
    ownedPivotCharts: chosen.filter(option => option.kind === 'ownedPivotChart').map(({ subUnitId, id }) => ({ subUnitId, pivotChartId: id })),
  }
}

export async function readPanelSlicerConnections(host: SlicerPanelHost, target: SlicerPanelTarget, slicerId: string): Promise<SlicerConnectionsPanelSnapshot> {
  const owner = captureSlicerPanelOwner(host, target), { workbook, view } = readSlicerPanelControl(owner, slicerId)
  const connections = getSlicerConnections(workbook, view), cacheId = getSlicerCache(workbook, view).id
  if (!connections) throw new SlicerPanelError('UNSUPPORTED_CONNECTIONS', '表格切片器使用本表筛选；请选择透视表或透视图切片器。')
  let reports: SlicerConnectionCandidate[]
  if (owner.studio) {
    const control = FOffice.newAPI(owner.studio).getWorkbook(owner.unitId)?.getSheetBySheetId(owner.sheetId)?.getSlicerControl(slicerId)
    if (!control) throw new SlicerPanelError('SLICER_NOT_FOUND', '所选切片器已删除或属于其他工作表，请重新选择。')
    reports = await control.getConnectionCandidates()
    if (!slicerPanelOwnerCurrent(owner)) throw new SlicerPanelError('STALE_CONNECTION_SOURCE', '连接列表已过期，请重新读取。')
  } else reports = getSlicerConnectionCandidates(workbook, view)
  const candidates = reports.filter(candidate => {
    const sheet = workbook.sheets.find(sheet => sheet.id === candidate.subUnitId)
    if (!sheet || !canViewWorksheetProtection(sheet, owner.userId)) return false
    const report = candidate.kind === 'pivotTable' ? workbook.pivotTables?.find(report => report.id === candidate.id)
      : workbook.charts?.find(chart => chart.id === candidate.id)?.ownedPivot
    if (!report) return false
    const ranges = candidate.kind === 'pivotTable' ? [report.outputRange ?? { startRow: report.anchor.row, endRow: report.anchor.row, startCol: report.anchor.col, endCol: report.anchor.col }]
      : sheetDrawingRefAffectedRanges(workbook, sheet.id, [{ kind: 'chart', id: candidate.id }])
    return canViewProtectedRanges(sheet, ranges, owner.userId)
  })
  const connected = new Set(slicerConnectionKeys(connections)), available = new Set(candidates.map(slicerConnectionKey))
  if ([...connected].some(key => !available.has(key))) throw new SlicerPanelError('UNAVAILABLE_CONNECTED_REPORT', '已有连接的报表不可访问或来源已失效，请恢复报表权限或来源后重新读取。')
  owner.assertCurrent()
  return { owner, slicerId, cacheId, connections: { pivotTables: connections.pivotTables.map(ref => ({ ...ref })),
    ownedPivotCharts: connections.ownedPivotCharts?.map(ref => ({ ...ref })) },
    options: candidates.map(candidate => ({ ...candidate, connected: connected.has(slicerConnectionKey(candidate)) })) }
}

export function slicerConnectionsPanelCurrent(snapshot: SlicerConnectionsPanelSnapshot, published = false): boolean {
  if (!slicerPanelOwnerCurrent(snapshot.owner, published)) return false
  try {
    const workbook = snapshot.owner.getWorkbook(), view = workbook.slicers?.find(view => view.id === snapshot.slicerId && view.hostSheetId === snapshot.owner.sheetId)
    return Boolean(view && getSlicerCache(workbook, view).id === snapshot.cacheId)
  } catch { return false }
}

export async function applyPanelSlicerConnections(snapshot: SlicerConnectionsPanelSnapshot, selectedKeys: readonly string[],
  isCurrent: () => boolean = () => true): Promise<boolean> {
  const current = () => isCurrent() && slicerConnectionsPanelCurrent(snapshot)
  if (!current()) throw new SlicerPanelError('STALE_CONNECTION_SOURCE', '连接列表已过期，请重新读取后再保存。')
  const { owner } = snapshot
  if (!canConfigurePanelSlicer(owner.host, owner.target, snapshot.slicerId)) return false
  return owner.execute({ id: 'sheet.command.set-slicer-connections', input: { ...slicerPanelOwnerContext(owner), unitId: owner.unitId,
    hostSheetId: owner.sheetId, slicerId: snapshot.slicerId, connections: selectedSlicerConnections(snapshot.options, selectedKeys) } }, isCurrent)
}
