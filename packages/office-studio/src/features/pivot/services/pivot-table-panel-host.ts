import { FOffice, type ChartComputationReadOptions } from '../../../api/facade.ts'
import type { OfficeStudio } from '../../../api/office-studio.ts'
import { clonePivotCommandInput } from '../../../api/pivot-command-runtime.ts'
import type { PivotTableModel, SlicerModel, WorkbookModel } from '../../../domain/model.ts'
import { cloneModel } from '../../../domain/serialization.ts'
import { ComputeError } from '../../../compute/errors.ts'
import { equivalentModelData } from '../../../platform/commands/model-equivalence.ts'
import { workbookTaskLifecycle } from '../../../platform/commands/workbook-task-lifecycle.ts'
import type { ExcelWorkbookView } from '../../../services/excelViewAdapter.ts'
import { prepareSheetViewFormulaModels } from '../../sheet-workbench/sheet-view-formulas.ts'
import { assertRangeProtectionChanges, assertWorksheetProtectionChanges } from '../../sheet-protection/range-protection.ts'
import { reconcileWorkbookDrawingStates } from '../../sheet-drawings/sheet-drawing-model-lifecycle.ts'
import { synchronizeSlicerSelections } from '../../slicer/slicer-engine.ts'
import { assertSlicerFilterPermission, assertSlicerViewPermission } from '../../slicer/slicer-permissions.ts'
import { isSlicerPanelCommand, slicerPanelCommandChangesFilter } from '../../slicer/slicer-panel-commands.ts'
import { copyWorkbookFormulaClock } from '../../formula/workbook-formula-clock.ts'
import { capturePivotChartPanelOwner, pivotChartPanelOwnerContext, pivotChartPanelOwnerCurrent } from './pivot-chart-panel-owner.ts'
import { withDeferredPivotRendering } from './pivot-calculation-runtime.ts'
import { synchronizeLinkedPivotChartReports } from './pivot-chart-report-lifecycle.ts'
import { getPivotDateFilter, getPivotFieldFilterCapabilities, getPivotGroupedFieldItems, getPivotLabelConditionFilter,
  getPivotManualFilterItemState, getPivotShowDataAsBaseItemOptions } from './pivot-engine.ts'
import { assertPivotReportReadPermission } from './pivot-report-permissions.ts'
import { readPivotTableFieldFilterModelSnapshot } from './pivot-table-field-filter-state.ts'
import { applyPivotTablePanelCommand, type PivotTablePanelCommand } from './pivot-table-panel-commands.ts'
import type { PivotChartCommandContext } from './pivot-chart-api-types.ts'
import type { PivotChartPanelCommandEffect } from './pivot-chart-panel-commands.ts'
import type { ChartConfig, ChartData } from '../../charts/chart-engine.ts'
import type { ChartComputedStatistics } from '../../charts/chart-derived.ts'
import type { ISheetSlicerItemsRequest, ISlicerDisplayMemberWindow, ISlicerSourceMetadata } from '../../slicer/slicer-member-query.ts'

export interface PivotTablePanelStandaloneSnapshot {
  view: ExcelWorkbookView
  unitId: string
  sheetId: string
  userId: string
  region: string
  revision: number
  navigationKey: string
  active: boolean
}
export interface PivotTablePanelPreparation {
  signal: AbortSignal
  assertCurrent(): void
  remainingTimeoutMs(): number
  chartAuthoring?: PivotChartPanelCommandEffect
  baseRevision?: number
}
export interface PivotTablePanelStandaloneContext {
  read(): PivotTablePanelStandaloneSnapshot
  prepare(candidate: WorkbookModel, before: WorkbookModel, preparation: PivotTablePanelPreparation): Promise<WorkbookModel>
  publish(candidate: WorkbookModel, owner: { current(): boolean; sameTarget(): boolean; accept(view: ExcelWorkbookView): void }): boolean
  history(): { canUndo: boolean; canRedo: boolean }
  navigateHistory(direction: 'undo' | 'redo'): Promise<void>
  readChartData?(workbook: WorkbookModel, sheetId: string, config: ChartConfig, options: ChartComputationReadOptions,
    preparation: PivotTablePanelPreparation): Promise<ChartData>
  readChartStatistics?(workbook: WorkbookModel, sheetId: string, config: ChartConfig, options: ChartComputationReadOptions,
    preparation: PivotTablePanelPreparation): Promise<ChartComputedStatistics>
  readSlicerMembers?(workbook: WorkbookModel, view: SlicerModel, options: ISheetSlicerItemsRequest,
    preparation: PivotTablePanelPreparation): Promise<ISlicerDisplayMemberWindow>
  readSlicerMetadata?(workbook: WorkbookModel, view: SlicerModel, preparation: PivotTablePanelPreparation): Promise<ISlicerSourceMetadata>
}
export interface PivotTablePanelHostContext {
  studio(): OfficeStudio | undefined
  workbookId(): string | undefined
  sheetId(): string
  active(): boolean
  standalone(): PivotTablePanelStandaloneContext | undefined
}

export function readPivotTablePanelWorkbook(context: PivotTablePanelHostContext): WorkbookModel | undefined {
  const studio = context.studio()
  if (studio) return studio.getWorkbookModel(context.workbookId() ?? studio.activeWorkbookId)
  const snapshot = context.standalone()?.read()
  if (!snapshot) return undefined
  return prepareSheetViewFormulaModels({ ...snapshot.view, id: snapshot.unitId, activeSheetId: snapshot.sheetId }, undefined, snapshot.region).workbook
}

/** Runtime owner, never snapshot data. Standalone publication is authorized by
 * the exact candidate and then by its actual view/revision receipt. */
export function capturePivotTablePanelOwner(context: PivotTablePanelHostContext) {
  const studio = context.studio(), standalone = context.standalone(), snapshot = !studio ? standalone?.read() : undefined
  const unitId = studio ? context.workbookId() ?? studio.activeWorkbookId : snapshot?.unitId
  const sheetId = context.sheetId()
  if (!unitId || !context.active() || !studio && (!standalone || !snapshot?.active || snapshot.sheetId !== sheetId)) {
    throw new Error('数据透视表面板已离开原工作簿或工作表。')
  }
  const studioOwner = studio ? capturePivotChartPanelOwner(studio, unitId, sheetId) : undefined
  const userId = studioOwner?.userId ?? snapshot!.userId, revision = studioOwner?.revision ?? snapshot!.revision
  const historyGeneration = studioOwner?.historyGeneration ?? revision + 1
  const navigationGeneration = studioOwner?.navigationGeneration ?? revision
  const initialSignature = snapshot ? JSON.stringify(snapshot.view) : ''
  let revoked = false, publishing = false, authorizedSignature = ''
  const commands = new Set<AbortController>()
  let published: { view: ExcelWorkbookView; revision: number } | undefined
  const sameTarget = () => {
    if (revoked || !context.active() || context.studio() !== studio || context.sheetId() !== sheetId) return false
    if (studio) return !studio.isDisposed && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
      && studio.currentUserId === userId && studio.workbenchNavigationGeneration === navigationGeneration
      && studio.getWorkbookModel(unitId)?.activeSheetId === sheetId
    if (context.standalone() !== standalone) return false
    const current = standalone!.read()
    return current.active && current.unitId === unitId && current.sheetId === sheetId && current.userId === userId
      && current.region === snapshot!.region && current.navigationKey === snapshot!.navigationKey
  }
  const current = (allowPublished = false): boolean => {
    if (!sameTarget()) return false
    if (studioOwner) return pivotChartPanelOwnerCurrent(studioOwner, allowPublished)
    const value = standalone!.read()
    if (value.view === snapshot!.view && value.revision === revision && JSON.stringify(value.view) === initialSignature) return true
    if (!allowPublished) return false
    if (published) return value.view === published.view && value.revision === published.revision && JSON.stringify(value.view) === authorizedSignature
    return publishing && JSON.stringify(value.view) === authorizedSignature
  }
  const assertCurrent = () => { if (!current()) throw new ComputeError('COMPUTE_STALE_RESULT', '透视表的工作簿、用户、选区或版本已更改') }
  const getWorkbook = (): WorkbookModel => {
    const workbook = readPivotTablePanelWorkbook(context)
    if (!workbook || workbook.id !== unitId) throw new Error('数据透视表的工作簿已关闭。')
    return workbook
  }
  const report = (pivotId: string): { workbook: WorkbookModel; report: PivotTableModel } => {
    assertCurrent()
    const workbook = getWorkbook(), report = workbook.pivotTables?.find(item => item.id === pivotId)
    if (!report) throw new Error('数据透视表已被删除。')
    assertPivotReportReadPermission(workbook, report, userId)
    return { workbook, report }
  }
  if (!current()) throw new Error('数据透视表面板目标已失效，请重新读取。')
  return {
    studio, standalone, unitId, sheetId, userId, revision, historyGeneration, navigationGeneration,
    current, sameTarget, assertCurrent, getWorkbook,
    revoke: () => { revoked = true; for (const controller of commands) controller.abort() },
    cancelPending: () => { for (const controller of commands) controller.abort() },
    context(): PivotChartCommandContext {
      assertCurrent()
      return studioOwner ? pivotChartPanelOwnerContext(studioOwner) : { host: 'workbench', expectedRevision: revision,
        expectedUserId: userId, expectedHistoryGeneration: historyGeneration, expectedNavigationGeneration: navigationGeneration }
    },
    changed(): boolean { return studio ? studio.getWorkbookRevision(unitId) !== revision : published !== undefined },
    history() {
      if (!studio) return standalone!.history()
      const history = studio.editor.history.units[unitId]
      return { canUndo: Boolean(history?.undo.length), canRedo: Boolean(history?.redo.length) }
    },
    async navigateHistory(direction: 'undo' | 'redo'): Promise<void> {
      assertCurrent()
      if (!studio) return standalone!.navigateHistory(direction)
      const book = FOffice.newAPI(studio).getWorkbook(unitId)
      if (!book) throw new Error('工作簿已关闭。')
      book[direction]()
    },
    getFilterSnapshot(pivotId: string, fieldId: string) {
      const value = report(pivotId), result = readPivotTableFieldFilterModelSnapshot(value.workbook, value.report, fieldId, userId)
      assertCurrent(); return result
    },
    getFieldItems(pivotId: string, fieldId: string) {
      const value = report(pivotId), items = getPivotGroupedFieldItems(value.workbook, value.report, fieldId)
      assertCurrent(); return items
    },
    getManualFilterItemState(pivotId: string, fieldId: string) {
      const value = report(pivotId), state = getPivotManualFilterItemState(value.workbook, value.report, fieldId)
      assertCurrent(); return state
    },
    getFilterConditions(pivotId: string, fieldId: string) {
      const value = report(pivotId), result = { capabilities: getPivotFieldFilterCapabilities(value.workbook, value.report, fieldId),
        date: getPivotDateFilter(value.report, fieldId), label: getPivotLabelConditionFilter(value.report, fieldId) }
      assertCurrent(); return result
    },
    getShowDataAsBaseItemOptions(pivotId: string, fieldId: string) {
      const value = report(pivotId), items = getPivotShowDataAsBaseItemOptions(value.workbook, value.report, fieldId)
      assertCurrent(); return items
    },
    async readChartData(config: ChartConfig, sheetId: string, options: ChartComputationReadOptions): Promise<ChartData> {
      assertCurrent()
      if (studio) {
        const sheet = FOffice.newAPI(studio).getWorkbook(unitId)?.getSheetBySheetId(sheetId)
        if (!sheet) throw new Error('透视图预览工作表已关闭。')
        const data = await sheet.getChartSettingsData(config, options); assertCurrent(); return data
      }
      if (!standalone!.readChartData) throw new Error('工作台未提供图表数据准备服务。')
      const lifecycle = workbookTaskLifecycle(options, assertCurrent)
      try {
        const data = await standalone!.readChartData(getWorkbook(), sheetId, config, options,
          { signal: lifecycle.signal, assertCurrent: lifecycle.check, remainingTimeoutMs: lifecycle.remainingTimeoutMs, baseRevision: revision })
        lifecycle.check(); return data
      } finally { lifecycle.dispose() }
    },
    async readChartStatistics(config: ChartConfig, sheetId: string, options: ChartComputationReadOptions): Promise<ChartComputedStatistics> {
      assertCurrent()
      if (studio) {
        const sheet = FOffice.newAPI(studio).getWorkbook(unitId)?.getSheetBySheetId(sheetId)
        if (!sheet) throw new Error('透视图预览工作表已关闭。')
        const data = await sheet.getChartSettingsStatistics(config, options); assertCurrent(); return data
      }
      if (!standalone!.readChartStatistics) throw new Error('工作台未提供图表统计准备服务。')
      const lifecycle = workbookTaskLifecycle(options, assertCurrent)
      try {
        const data = await standalone!.readChartStatistics(getWorkbook(), sheetId, config, options,
          { signal: lifecycle.signal, assertCurrent: lifecycle.check, remainingTimeoutMs: lifecycle.remainingTimeoutMs, baseRevision: revision })
        lifecycle.check(); return data
      } finally { lifecycle.dispose() }
    },
    async readSlicerMembers(id: string, options: ISheetSlicerItemsRequest): Promise<ISlicerDisplayMemberWindow> {
      assertCurrent()
      if (studio) {
        const control = FOffice.newAPI(studio).getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getSlicerControl(id)
        if (!control) throw new Error('切片器已删除。')
        const result = await control.getDisplayMemberWindow(options); assertCurrent(); return result
      }
      const workbook = getWorkbook(), view = workbook.slicers?.find(view => view.id === id && view.hostSheetId === sheetId)
      if (!view || !standalone!.readSlicerMembers) throw new Error('工作台切片器来源或成员查询服务不可用。')
      const lifecycle = workbookTaskLifecycle(options, assertCurrent)
      try {
        const result = await standalone!.readSlicerMembers(workbook, view, options,
          { signal: lifecycle.signal, assertCurrent: lifecycle.check, remainingTimeoutMs: lifecycle.remainingTimeoutMs, baseRevision: revision })
        lifecycle.check(); return result
      } finally { lifecycle.dispose() }
    },
    async readSlicerMetadata(id: string, signal?: AbortSignal): Promise<ISlicerSourceMetadata> {
      assertCurrent()
      if (studio) {
        const control = FOffice.newAPI(studio).getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getSlicerControl(id)
        if (!control) throw new Error('切片器或时间线已删除。')
        const result = await control.getCanvasSourceMetadata(signal); assertCurrent(); return result
      }
      const workbook = getWorkbook(), view = workbook.slicers?.find(view => view.id === id && view.hostSheetId === sheetId)
      if (!view || !standalone!.readSlicerMetadata) throw new Error('工作台切片器来源或日期元数据服务不可用。')
      const lifecycle = workbookTaskLifecycle({ signal }, assertCurrent)
      try {
        const result = await standalone!.readSlicerMetadata(workbook, view,
          { signal: lifecycle.signal, assertCurrent: lifecycle.check, remainingTimeoutMs: lifecycle.remainingTimeoutMs, baseRevision: revision })
        lifecycle.check(); return result
      } finally { lifecycle.dispose() }
    },
    async execute(raw: PivotTablePanelCommand, uiCurrent: () => boolean = () => true): Promise<boolean> {
      const assertCommandCurrent = () => { assertCurrent(); if (!uiCurrent()) throw new ComputeError('COMPUTE_STALE_RESULT', '透视面板命令会话已更改') }
      assertCommandCurrent()
      const input = clonePivotCommandInput(raw.input)
      if (input.unitId !== unitId || input.hostSheetId !== undefined && input.hostSheetId !== sheetId) {
        throw new TypeError('透视表命令宿主身份不一致。')
      }
      const controller = new AbortController(), incoming = raw.input.signal
      const abort = () => controller.abort(incoming?.reason)
      if (incoming?.aborted) abort(); else incoming?.addEventListener('abort', abort, { once: true })
      commands.add(controller)
      const command = { id: raw.id, input: { ...input, signal: controller.signal } } as PivotTablePanelCommand
      try {
        const lifecycle = workbookTaskLifecycle(command.input, assertCommandCurrent)
        try {
          lifecycle.check()
          if (studio) return await studio.executeCommand<typeof command.input, boolean>(command.id, command.input)
          const before = getWorkbook(), candidate = copyWorkbookFormulaClock(before, cloneModel(before))
          let chartAuthoring: PivotChartPanelCommandEffect | undefined
          withDeferredPivotRendering(candidate, () => {
            chartAuthoring = applyPivotTablePanelCommand(candidate, command, userId)
            synchronizeSlicerSelections(candidate, before)
            synchronizeLinkedPivotChartReports(before, candidate)
          })
          lifecycle.check()
          if (equivalentModelData(before, candidate, ['modified'])) return false
          const prepared = await standalone!.prepare(candidate, before, { signal: lifecycle.signal, assertCurrent: lifecycle.check,
            remainingTimeoutMs: lifecycle.remainingTimeoutMs, chartAuthoring, baseRevision: revision })
          lifecycle.check()
          const beforeControls = new Map((before.slicers ?? []).map(view => [view.id, view])), afterControls = new Map((prepared.slicers ?? []).map(view => [view.id, view]))
          for (const id of new Set([...beforeControls.keys(), ...afterControls.keys()])) if (!equivalentModelData(beforeControls.get(id), afterControls.get(id))) {
            const previous = beforeControls.get(id), next = afterControls.get(id)
            if (previous) assertSlicerViewPermission(before, previous, userId, true)
            if (next) assertSlicerViewPermission(prepared, next, userId, true)
          }
          if (isSlicerPanelCommand(command) && slicerPanelCommandChangesFilter(command)) {
            const slicer = afterControls.get(command.input.slicerId)
            if (slicer) assertSlicerFilterPermission(prepared, slicer, userId)
          }
          assertWorksheetProtectionChanges(before, prepared, userId); assertRangeProtectionChanges(before, prepared, userId)
          reconcileWorkbookDrawingStates(before, prepared)
          prepared.modified = true
          if (equivalentModelData(before, prepared, ['modified'])) return false
          lifecycle.check()
          const accepted = standalone!.publish(prepared, { current: () => { lifecycle.check(); return true }, sameTarget,
            accept: view => { lifecycle.check(); authorizedSignature = JSON.stringify(view); publishing = true } })
          if (!accepted) return false
          const receipt = standalone!.read()
          if (!sameTarget() || JSON.stringify(receipt.view) !== authorizedSignature) throw new ComputeError('COMPUTE_STALE_RESULT', '透视表发布宿主已变化')
          published = { view: receipt.view, revision: receipt.revision }
          return true
        } finally { publishing = false; lifecycle.dispose() }
      } finally { commands.delete(controller); incoming?.removeEventListener('abort', abort) }
    },
  }
}

export type PivotTablePanelOwner = ReturnType<typeof capturePivotTablePanelOwner>
