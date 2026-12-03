import { createBlankSheet, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'
import { drawingAffineFromFrame } from '../../domain/drawing-affine.ts'
import { rebindWorksheetScopedNames } from '../sheet-workbench/sheet-worksheet-references.ts'
import { planWorksheetRemove, planWorksheetRename } from '../sheet-workbench/sheet-worksheet-lifecycle.ts'
import { createUniqueSheetName, validateSheetName } from '../sheet-workbench/sheet-workbench.ts'
import { createSheetDrawingScene, reconcileSheetDrawingState, sheetDrawingRefAffectedRanges } from '../sheet-drawings/sheet-drawing-host.ts'
import { primaryChartForSheet, readChartSheet, CHART_SHEET_METADATA_KEY } from './chart-sheet-model.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { assertChartReadPermission } from './services/chart-statistics-service.ts'
import { fitChartSheetChild } from './chart-sheet-presentation.ts'
import { drawingGraph, drawingRefKey } from '../drawing-groups/drawing-group-model.ts'
import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'

export const CHART_SHEET_COMMANDS = { create: 'sheet.command.create-chart-sheet', move: 'sheet.command.move-chart' } as const
export type ChartMoveTarget = { type: 1; name: string; index?: number; sheetId?: string } | { type: 2; subUnitId: string }
export interface ChartSheetMovePlan { workbook: WorkbookModel; sheetId: string; removedSheetId?: string }

/** Fixed v1.6.0 A4 landscape page minus its published chart margins, in CSS pixels. */
export const DEFAULT_CHART_SHEET_SIZE = { width: 1124 - 134.4 - 32 / 3, height: 794 - 144 - 32 / 3 }

export function planChartSheetMove(original: WorkbookModel, chartId: string, sourceId: string, target: ChartMoveTarget,
  userId: string): ChartSheetMovePlan {
  const current = original.charts?.find(chart => chart.id === chartId && chart.sheetId === sourceId)
  const source = original.sheets.find(sheet => sheet.id === sourceId)
  if (!current || !source) throw new Error('图表或源工作表不存在。')
  if (!canEditWorksheetProtection(source, userId)) throw new Error('当前用户不能移动源工作表中的图表。')
  assertChartReadPermission(original, current, userId)
  const graph = drawingGraph(createSheetDrawingScene(original, sourceId))
  if (graph.parents.get(drawingRefKey({ kind: 'chart', id: chartId }))) throw new Error('请先取消图表组合，再移动到其他工作表。')
  const primary = primaryChartForSheet(original, sourceId)?.id === chartId
  if (primary && target.type === 1) {
    const plan = planWorksheetRename(original, sourceId, target.name, userId)
    return { workbook: plan.workbook, sheetId: sourceId }
  }
  if (target.type === 2 && target.subUnitId === sourceId) return { workbook: cloneModel(original), sheetId: sourceId }
  if (primary && (Object.keys(source.cells).length || original.charts?.some(chart => chart.sheetId === sourceId && chart.id !== chartId))) {
    throw new Error('请先移走子图表并清除图表工作表中的单元格，再移出主图。')
  }
  let candidate = cloneModel(original)
  const chart = candidate.charts!.find(chart => chart.id === chartId)!
  let destination = target.type === 2 ? candidate.sheets.find(sheet => sheet.id === target.subUnitId) : undefined
  if (target.type === 1) {
    const name = target.name.trim() || createUniqueSheetName(candidate.sheets, '图表')
    const validation = validateSheetName(name, candidate.sheets)
    if (!validation.valid) throw new Error(validation.message)
    const index = target.index ?? original.sheets.findIndex(sheet => sheet.id === sourceId)
    if (!Number.isSafeInteger(index) || index < 0 || index > candidate.sheets.length) throw new RangeError('图表工作表位置无效。')
    destination = createBlankSheet(name)
    if (target.sheetId) destination.id = target.sheetId
    if (candidate.sheets.some(sheet => sheet.id === destination!.id)) throw new Error('图表工作表 ID 已存在。')
    destination.zoomToFit = true; destination.showGridlines = false
    destination.metadata = { [CHART_SHEET_METADATA_KEY]: { version: 1, primaryChartId: chartId, zoomToFit: true } }
    candidate.sheets.splice(index, 0, destination)
  }
  if (!destination || destination.id === sourceId || destination.visible === false
    || !canViewWorksheetProtection(destination, userId) || !canEditWorksheetProtection(destination, userId)) {
    throw new Error('目标工作表不存在、不可见或不能编辑。')
  }
  const targetPrimary = primaryChartForSheet(candidate, destination.id)
  if (target.type === 2 && readChartSheet(destination) && !targetPrimary) throw new Error('目标图表工作表缺少主图。')
  chart.source.sheetId ??= sourceId
  chart.sheetId = destination.id
  if (chart.ownedPivot) chart.ownedPivot.anchor.subUnitId = destination.id
  if (target.type === 1) {
    chart.position = { x: GRID_HEADER_WIDTH, y: GRID_HEADER_HEIGHT }; chart.size = { ...DEFAULT_CHART_SHEET_SIZE }
    chart.drawingGeometry = drawingAffineFromFrame({ left: 0, top: 0, ...chart.size })
  } else if (targetPrimary) fitChartSheetChild(chart, targetPrimary)
  else if (primary) {
    chart.position = { x: GRID_HEADER_WIDTH + 24, y: GRID_HEADER_HEIGHT + 24 }; chart.size = { width: 480, height: 300 }
    chart.drawingGeometry = drawingAffineFromFrame({ left: 24, top: 24, ...chart.size })
  }
  chart.revision++
  if (!canEditProtectedRanges(source, sheetDrawingRefAffectedRanges(original, sourceId, [{ kind: 'chart', id: chartId }]), userId)) {
    throw new Error('源图表位置受保护，不能移动。')
  }
  const candidateSource = candidate.sheets.find(sheet => sheet.id === sourceId)!
  // Reconcile after changing the actual owner; explicit removal preserves sibling/group identities.
  reconcileSheetDrawingState(candidate, sourceId, candidateSource.drawingState ? { removedRefs: [{ kind: 'chart', id: chartId }] } : {})
  const movedDrawings: SheetDrawingRef[] = [{ kind: 'chart', id: chartId }, ...(primary ? candidateSource.drawingState?.rootOrder ?? [] : [])]
  if (primary) {
    // Other drawings remain editable on the destination instead of disappearing with their page host.
    destination.images = [...(destination.images ?? []), ...(candidateSource.images ?? [])]
    destination.shapes = [...(destination.shapes ?? []), ...(candidateSource.shapes ?? []).map(shape => ({ ...shape, sheetId: destination!.id }))]
    for (const control of candidate.slicers ?? []) if (control.hostSheetId === sourceId) control.hostSheetId = destination.id
    if (candidateSource.drawingState) {
      const state = destination.drawingState ?? { version: 1 as const, revision: 0, rootOrder: [], groups: [] }
      destination.drawingState = { ...state, revision: state.revision + 1,
        rootOrder: [...state.rootOrder, ...candidateSource.drawingState.rootOrder], groups: [...state.groups, ...candidateSource.drawingState.groups] }
    }
    candidateSource.images = []; candidateSource.shapes = []
    candidate = planWorksheetRemove(candidate, sourceId, userId).workbook
    destination = candidate.sheets.find(sheet => sheet.id === destination!.id)!
  }
  const state = reconcileSheetDrawingState(candidate, destination.id)
  if (target.type === 1) state.rootOrder = [{ kind: 'chart', id: chartId }, ...state.rootOrder.filter(ref => ref.kind !== 'chart' || ref.id !== chartId)]
  if (!canEditProtectedRanges(destination, sheetDrawingRefAffectedRanges(candidate, destination.id, movedDrawings), userId)) {
    throw new Error('目标图表位置受保护，不能移动。')
  }
  rebindWorksheetScopedNames(candidate.metadata, original.sheets, candidate.sheets)
  for (const sheet of candidate.sheets) rebindWorksheetScopedNames(sheet.metadata, original.sheets, candidate.sheets)
  candidate.activeSheetId = destination.id
  return { workbook: candidate, sheetId: destination.id, ...(primary ? { removedSheetId: sourceId } : {}) }
}
