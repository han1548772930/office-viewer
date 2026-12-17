import { SheetCopyTypes } from '../domain/sheet-clipboard-modes.ts'
import type { OfficeStudio, WorkbookCommitOptions } from './office-studio.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { ComputeError } from '../compute/errors.ts'
import { cloneModel } from '../domain/serialization.ts'
import type { CellRange, WorkbookModel } from '../domain/model.ts'
import type { SheetClipboardCommandInput, SheetClipboardLocation, SheetClipboardPasteResult, SheetClipboardSnapshot } from '../features/sheet-workbench/sheet-clipboard-types.ts'
import { iterateCrossWorkbookCutPlan, type CrossWorkbookCutPlan } from '../features/sheet-workbench/sheet-clipboard-cross-workbook.ts'
import { drainSheetRangePlan } from '../features/sheet-workbench/sheet-range-execution.ts'
import { planSheetRangeInWorker, type SheetRangePlanOutcome } from '../features/sheet-workbench/sheet-range-worker-plan.ts'
import { sheetClipboardChangedValueRanges } from '../features/sheet-workbench/sheet-clipboard-changes.ts'
import { sheetClipboardLinkTargetName } from '../features/sheet-workbench/sheet-clipboard-external-links.ts'
import { crossCutDependencyScopes } from '../features/sheet-workbench/sheet-clipboard-cross-dependencies.ts'
import { sheetClipboardObjectRange } from '../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { chartDrawingWorldBounds } from '../features/charts/chart-drawing-affine.ts'

export function requireSheetClipboardCutSource(api: OfficeStudio, destinationId: string, clipboard: SheetClipboardSnapshot): WorkbookModel {
  const location = clipboard.source, owned = api.sheetClipboard.clipboard
  if (!location || clipboard.copyType !== SheetCopyTypes.Cut || clipboard.portable || clipboard.externalFormat || clipboard.formulaOnly
    || owned?.id !== clipboard.id || owned.copyType !== SheetCopyTypes.Cut || JSON.stringify(owned.source) !== JSON.stringify(location)) {
    throw new Error('跨簿剪切必须来自本工作台中仍有效的剪切选区。')
  }
  const source = api.getWorkbookModel(location.unitId), sheet = source?.sheets.find(sheet => sheet.id === location.sheetId)
  if (!source || !sheet || sheet.name !== location.sheetName
    || location.historyGeneration !== api.editor.history.captureSavepoint(location.unitId).generation) throw new Error('剪切源已关闭、重新打开或改名，请重新剪切。')
  api.assertCanCopyContent(source.id!)
  api.assertCanViewWorksheet(source.id!, sheet.id); api.assertCanEditWorksheet(source.id!, sheet.id)
  api.assertCanViewRange(source.id!, sheet.id, location.range); api.assertCanEditRange(source.id!, sheet.id, location.range)
  if (source.id !== destinationId) {
    const destination = api.getWorkbookModel(destinationId)
    if (!destination) throw new Error('剪切目标已关闭。')
    const names = new Set([source, destination].map(book => sheetClipboardLinkTargetName(book.name).toLowerCase()))
    if (names.size !== 2 || api.getWorkbookIds().some(id => id !== source.id && id !== destinationId
      && names.has(sheetClipboardLinkTargetName(api.getWorkbookModel(id)!.name).toLowerCase()))) {
      throw new Error('跨簿剪切的文件名存在歧义，请先为工作簿设置不同名称。')
    }
  }
  return source
}

/** Captures two source lifetimes before any await. Worker output is only a
 * candidate; permissions and owner identities are rechecked at publication. */
export function* runCrossWorkbookCut(api: OfficeStudio, destination: WorkbookModel, target: SheetClipboardLocation,
  clipboard: SheetClipboardSnapshot, input: SheetClipboardCommandInput, assertTarget: () => void,
  selection: (ranges: readonly CellRange[]) => WorkbookCommitOptions['selections'], compute?: OfficeComputeClient,
): Generator<Promise<SheetRangePlanOutcome | boolean>, SheetClipboardPasteResult, SheetRangePlanOutcome | boolean> {
  const source = requireSheetClipboardCutSource(api, target.unitId, clipboard), sourceId = source.id!
  const sourceRevision = api.getWorkbookRevision(sourceId), targetRevision = api.getWorkbookRevision(target.unitId)
  const sourceHistory = api.editor.history.captureSavepoint(sourceId), targetHistory = api.editor.history.captureSavepoint(target.unitId)
  const userId = api.currentUserId, region = api.regionalSettings.region.value
  const sourcePermissions = api.getWorkbookProtectionPermissionGeneration(sourceId), targetPermissions = api.getWorkbookProtectionPermissionGeneration(target.unitId)
  const dependencies = crossCutDependencyScopes(source, clipboard)
  const assertCurrent = () => {
    assertTarget()
    if (api.getWorkbookModel(sourceId) !== source || api.getWorkbookRevision(sourceId) !== sourceRevision
      || api.editor.history.captureSavepoint(sourceId).generation !== sourceHistory.generation
      || api.editor.history.captureSavepoint(sourceId).revision !== sourceHistory.revision
      || sourcePermissions !== api.getWorkbookProtectionPermissionGeneration(sourceId)
      || targetPermissions !== api.getWorkbookProtectionPermissionGeneration(target.unitId)
      || requireSheetClipboardCutSource(api, target.unitId, clipboard) !== source) {
      throw new ComputeError('COMPUTE_STALE_RESULT', '剪切源的内容、历史或权限已改变')
    }
    for (const scope of [...dependencies.target.values(), ...dependencies.retained.values()]) {
      api.assertCanViewWorksheet(sourceId, scope.sheetId)
      api.assertCanViewRange(sourceId, scope.sheetId, scope.range)
    }
    for (const id of [...dependencies.reports, ...dependencies.retainedReports]) {
      const report = source.pivotTables!.find(report => report.id === id)!
      api.assertCanViewWorksheet(sourceId, report.anchor.subUnitId)
      api.assertCanViewRange(sourceId, report.anchor.subUnitId, report.outputRange ?? { startRow: report.anchor.row,
        endRow: report.anchor.row, startCol: report.anchor.col, endCol: report.anchor.col })
    }
    for (const id of [...dependencies.ownedCharts, ...dependencies.retainedOwnedCharts]) {
      const chart = source.charts?.find(chart => chart.id === id)
      if (!chart?.ownedPivot) throw new Error('关联的独立透视图已改变。')
      api.assertCanViewWorksheet(sourceId, chart.sheetId)
      api.assertCanViewRange(sourceId, chart.sheetId, sheetClipboardObjectRange(source, chart.sheetId, chartDrawingWorldBounds(chart)))
    }
  }
  assertCurrent()
  let plan: CrossWorkbookCutPlan
  if (compute) {
    const cells = clipboard.rows.length * clipboard.columns.length
    const outcome = (yield planSheetRangeInWorker(destination, { operation: 'crossCut', target, sourceUnitId: sourceId,
      sourceRevision, sourceHistoryGeneration: sourceHistory.generation }, { ...input, compute, userId, region,
      revision: targetRevision, assertCurrent, visitedCells: cells + dependencies.cells, maxNewCells: cells + dependencies.cells }, clipboard, undefined, source)) as SheetRangePlanOutcome
    assertCurrent()
    if (!outcome.cutSource || !outcome.details.crossCut) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '跨簿剪切缺少源候选')
    plan = { source: outcome.cutSource, target: outcome.workbook, ...outcome.details.crossCut }
  } else plan = drainSheetRangePlan(iterateCrossWorkbookCutPlan(source, destination, target, clipboard,
    { userId, region, sourceHistoryGeneration: sourceHistory.generation }))
  if (!plan.result.accepted) return cloneModel(plan.result)
  for (const [unitId, affected] of [[sourceId, plan.sourceRanges], [target.unitId, plan.targetRanges]] as const) {
    for (const [sheetId, ranges] of Object.entries(affected)) {
      api.assertCanViewWorksheet(unitId, sheetId); api.assertCanEditWorksheet(unitId, sheetId)
      for (const range of ranges) { api.assertCanViewRange(unitId, sheetId, range); api.assertCanEditRange(unitId, sheetId, range) }
    }
  }
  assertCurrent()
  const options = { assertCurrent, preserveStyleInheritance: true, signal: input.signal, timeoutMs: input.timeoutMs,
    onFormulaProgress: input.onProgress, onPivotProgress: input.onProgress }
  const candidates = [{ unitId: sourceId, candidate: plan.source,
    options: { ...options, expectedRevision: sourceRevision, expectedHistoryGeneration: sourceHistory.generation } },
  { unitId: target.unitId, candidate: plan.target,
    options: { ...options, expectedRevision: targetRevision, expectedHistoryGeneration: targetHistory.generation, selections: selection(plan.result.ranges) } }]
  const changed = compute ? (yield api.commitWorkbookCandidatesAsync('跨工作簿剪切', candidates)) as boolean
    : api.commitWorkbookCandidates('跨工作簿剪切', candidates)
  if (changed) {
    api.sheetClipboard.consumeCut(clipboard.id)
    for (const [before, after] of [[source, plan.source], [destination, plan.target]] as const) for (const sheet of after.sheets) {
      const original = before.sheets.find(item => item.id === sheet.id)
      const ranges = sheetClipboardChangedValueRanges(original ?? { ...sheet, cells: {} }, sheet)
      if (ranges.length) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: after.id!, sheetId: sheet.id,
        ranges: ranges.map(range => ({ unitId: after.id!, sheetId: sheet.id, startRow: range.startRow, endRow: range.endRow,
          startColumn: range.startCol, endColumn: range.endCol })) }))
    }
  }
  return { ...cloneModel(plan.result), changed }
}
