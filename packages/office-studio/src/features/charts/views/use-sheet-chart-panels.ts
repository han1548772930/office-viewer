import { computed, onScopeDispose, ref, shallowRef, watch } from 'vue'
import { FOffice, type FWorksheet } from '../../../api/facade'
import type { OfficeStudio } from '../../../api/office-studio'
import type { ChartModel } from '../../../domain/model'
import type { ChartConfig, ChartData } from '../chart-engine'
import type { ChartComputedStatistics } from '../chart-derived'
import type { ChartSettingsSourceSheet } from '../chart-settings-draft'
import type { ChartSettingsSourceLoader, ChartSettingsStatisticsLoader } from '../chart-settings-data'
import { ComputeError } from '../../../compute/errors.ts'
import { normalizeChartEditPanelRoute, type ChartEditPanelRoute } from '../chart-edit-panel-route'
import type { PivotChartPanelOpenInput } from '../../pivot/services/pivot-chart-panel-state.ts'
import { capturePivotTablePanelOwner, type PivotTablePanelHostContext, type PivotTablePanelOwner,
  type PivotTablePanelStandaloneContext } from '../../pivot/services/pivot-table-panel-host.ts'

type ChartPatch = Partial<Omit<ChartModel, 'id' | 'sheetId' | 'revision'>>

interface SheetChartPanelHost {
  studio: () => OfficeStudio | undefined
  standalone?: () => PivotTablePanelStandaloneContext | undefined
  unitId: () => string | undefined
  sheetId: () => string | undefined
  sheets: () => ChartSettingsSourceSheet[]
  active: () => boolean
  canRestoreFocus: () => boolean
  refresh: (studio: OfficeStudio, unitId: string) => void
  focus: () => void
  notify: (message: string) => void
}

interface ChartPanelLocation {
  key: number
  studio?: OfficeStudio
  standalone?: PivotTablePanelStandaloneContext
  unitId: string
  sheetId: string
  sheets: ChartSettingsSourceSheet[]
}
interface ChartPanelTarget extends ChartPanelLocation {
  studio: OfficeStudio
  setOpen: (open: boolean) => void
  closed: () => void
}
interface ChartPanelReaders { loadSource: ChartSettingsSourceLoader; loadStatistics: ChartSettingsStatisticsLoader }
interface ChartInsertTarget extends ChartPanelTarget, ChartPanelReaders { config: ChartConfig; apply: (config: ChartConfig) => Promise<void> }
interface ChartEditorTarget extends ChartPanelTarget, ChartPanelReaders { chartId: string; chart: ChartModel; navigationCurrent: () => boolean; apply: (patch: ChartPatch) => Promise<void> }
interface PivotChartTarget extends ChartPanelLocation, PivotChartPanelOpenInput {
  owner: PivotTablePanelOwner
  setOpen: (open: boolean) => void
  closed: () => void
  applied: () => void
  setBusy: (busy: boolean) => void
  ownerChanged: (owner: PivotTablePanelOwner) => void
}

/** Panel callbacks retain their originating unit, even after the workbench switches. */
export function useSheetChartPanels(host: SheetChartPanelHost) {
  const chartModalOpen = ref(false), chartEditorOpen = ref(false), pivotChartPanelOpen = ref(false)
  const chartInsertBusy = ref(false), chartEditorBusy = ref(false), pivotChartBusy = ref(false)
  const chartError = ref(''), editorError = ref('')
  const chartInsertContext = shallowRef<ChartInsertTarget>()
  const chartEditorContext = shallowRef<ChartEditorTarget>()
  const chartEditorRoute = shallowRef<ChartEditPanelRoute>(), chartEditorRouteKey = ref(0)
  const pivotChartContext = shallowRef<PivotChartTarget>()
  const sourceRevision = ref(0)
  let generation = 0, disposed = false

  const current = (target: ChartPanelLocation): boolean => !disposed && host.active()
    && host.studio() === target.studio && (Boolean(target.studio) || host.standalone?.() === target.standalone)
    && host.unitId() === target.unitId && host.sheetId() === target.sheetId
  const anyOpen = (): boolean => chartModalOpen.value || chartEditorOpen.value || pivotChartPanelOpen.value
  function restoreFocus(target: ChartPanelLocation): void {
    if (current(target) && !anyOpen() && host.canRestoreFocus()) host.focus()
  }
  function target(): Omit<ChartPanelTarget, 'setOpen' | 'closed'> | undefined {
    const studio = host.studio(), unitId = host.unitId(), sheetId = host.sheetId()
    if (!studio || !unitId || !sheetId || !host.active()) {
      host.notify('图表命令上下文尚未绑定到活动工作簿。')
      return undefined
    }
    return { key: ++generation, studio, unitId, sheetId, sheets: [...host.sheets()] }
  }
  function closeChartPanels(): void {
    pivotChartContext.value?.owner.cancelPending()
    chartModalOpen.value = false
    chartEditorOpen.value = false
    pivotChartPanelOpen.value = false
  }
  function releaseChartPanelSessions(): void {
    closeChartPanels()
    chartInsertContext.value = undefined
    chartEditorContext.value = undefined
    chartEditorRoute.value = undefined; chartEditorRouteKey.value++
    pivotChartContext.value?.owner.revoke(); pivotChartContext.value = undefined
    chartInsertBusy.value = false
    chartEditorBusy.value = false
    pivotChartBusy.value = false
    chartError.value = ''
    editorError.value = ''
  }
  function refresh(target: ChartPanelTarget): void {
    if (!current(target)) return
    sourceRevision.value += 1
    host.refresh(target.studio, target.unitId)
  }
  function canOpen(): boolean { return !chartInsertBusy.value && !chartEditorBusy.value && !pivotChartBusy.value && !disposed }

  async function readSettings<T>(target: ChartPanelTarget, options: { signal: AbortSignal }, active: () => boolean, read: (sheet: FWorksheet) => Promise<T>): Promise<T> {
    const assertCurrent = (): void => {
      if (options.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '图表设置数据读取已取消')
      if (!current(target) || !active()) throw new ComputeError('COMPUTE_STALE_RESULT', '图表设置面板上下文已更新')
    }
    assertCurrent()
    const sheet = FOffice.newAPI(target.studio).getWorkbook(target.unitId)?.getSheetBySheetId(target.sheetId)
    if (!sheet) throw new Error('图表所属的工作簿或工作表已经关闭。')
    const data = await read(sheet)
    assertCurrent()
    return data
  }

  function readSource(target: ChartPanelTarget, config: ChartConfig, options: { signal: AbortSignal }, active: () => boolean): Promise<ChartData> {
    return readSettings(target, options, active, sheet => sheet.getChartSettingsData(config, options))
  }
  function readStatistics(target: ChartPanelTarget, config: ChartConfig, options: { signal: AbortSignal }, active: () => boolean): Promise<ChartComputedStatistics> {
    return readSettings(target, options, active, sheet => sheet.getChartSettingsStatistics(config, options))
  }

  function openInsertChart(config: ChartConfig): void {
    if (!canOpen()) return
    const captured = target()
    if (!captured) return
    closeChartPanels()
    const session: ChartInsertTarget = { ...captured, config,
      loadSource: (config, options) => readSource(session, config, options, () => chartInsertContext.value === session && chartModalOpen.value),
      loadStatistics: (config, options) => readStatistics(session, config, options, () => chartInsertContext.value === session && chartModalOpen.value),
      setOpen(open) {
        if (chartInsertContext.value === session && (open ? current(session) : !chartInsertBusy.value)) chartModalOpen.value = open
      },
      closed() {
        if (chartInsertContext.value !== session || chartModalOpen.value) return
        chartInsertContext.value = undefined
        chartInsertBusy.value = false
        chartError.value = ''
        restoreFocus(session)
      },
      async apply(nextConfig) {
        if (chartInsertContext.value !== session || !chartModalOpen.value || chartInsertBusy.value || !current(session)) return
        chartInsertBusy.value = true
        chartError.value = ''
        try {
          const sheet = FOffice.newAPI(session.studio).getWorkbook(session.unitId)?.getSheetBySheetId(session.sheetId)
          if (!sheet) throw new Error('图表所属的工作簿或工作表已经关闭。')
          await sheet.insertChart(nextConfig)
          if (chartInsertContext.value !== session || !current(session)) return
          refresh(session)
          if (chartInsertContext.value === session) chartModalOpen.value = false
        } catch (reason) {
          if (chartInsertContext.value === session && current(session)) chartError.value = reason instanceof Error ? reason.message : '图表数据范围不可用。'
        } finally {
          if (chartInsertContext.value === session) chartInsertBusy.value = false
        }
      },
    }
    chartInsertContext.value = session
    chartError.value = ''
    chartModalOpen.value = true
  }

  function openChartEditor(chart: ChartModel, requestedRoute?: ChartEditPanelRoute): boolean {
    if (!canOpen()) return false
    const route = requestedRoute === undefined ? undefined : normalizeChartEditPanelRoute(requestedRoute)
    const existing = chartEditorContext.value
    if (existing && current(existing) && existing.chartId === chart.id && existing.sheetId === chart.sheetId) {
      // A route change is navigation. Keep the session and the Drawer draft.
      chartEditorRoute.value = route; chartEditorRouteKey.value++; chartEditorOpen.value = true
      return true
    }
    const captured = target()
    if (!captured || chart.sheetId !== captured.sheetId) return false
    closeChartPanels()
    const session: ChartEditorTarget = { ...captured, chartId: chart.id, chart,
      navigationCurrent: () => chartEditorContext.value === session && chartEditorOpen.value && current(session) && host.canRestoreFocus(),
      loadSource: (config, options) => readSource(session, config, options, () => chartEditorContext.value === session && chartEditorOpen.value),
      loadStatistics: (config, options) => readStatistics(session, config, options, () => chartEditorContext.value === session && chartEditorOpen.value),
      setOpen(open) {
        if (chartEditorContext.value === session && (open ? current(session) : !chartEditorBusy.value)) chartEditorOpen.value = open
      },
      closed() {
        if (chartEditorContext.value !== session || chartEditorOpen.value) return
        chartEditorContext.value = undefined
        chartEditorRoute.value = undefined
        chartEditorBusy.value = false
        editorError.value = ''
        restoreFocus(session)
      },
      async apply(patch) {
        if (chartEditorContext.value !== session || !chartEditorOpen.value || chartEditorBusy.value || !current(session)) return
        chartEditorBusy.value = true
        editorError.value = ''
        try {
          const chart = FOffice.newAPI(session.studio).getWorkbook(session.unitId)?.getSheetBySheetId(session.sheetId)?.getChartById(session.chartId)
          if (!chart) throw new Error('图表所属的工作簿或图表已经关闭。')
          await chart.update(patch)
          if (chartEditorContext.value === session && current(session)) refresh(session)
        } catch (reason) {
          if (chartEditorContext.value === session && current(session)) editorError.value = reason instanceof Error ? reason.message : '图表设置未能应用。'
        } finally {
          if (chartEditorContext.value === session) chartEditorBusy.value = false
        }
      },
    }
    chartEditorContext.value = session
    chartEditorRoute.value = route; chartEditorRouteKey.value++
    editorError.value = ''
    chartEditorOpen.value = true
    return true
  }

  function openPivotChart(input: PivotChartPanelOpenInput = {}): boolean {
    if (!canOpen()) return false
    const studio = host.studio(), standalone = studio ? undefined : host.standalone?.(), unitId = host.unitId(), sheetId = host.sheetId()
    if (!unitId || !sheetId || !host.active() || !studio && !standalone) {
      host.notify('透视图命令上下文尚未绑定到活动工作簿。'); return false
    }
    const captured: ChartPanelLocation = { key: ++generation, studio, standalone, unitId, sheetId, sheets: [...host.sheets()] }
    const context: PivotTablePanelHostContext = { studio: host.studio, workbookId: host.unitId,
      sheetId: () => host.sheetId() ?? '', active: host.active, standalone: () => host.standalone?.() }
    let owner: PivotTablePanelOwner
    try { owner = capturePivotTablePanelOwner(context) }
    catch (reason) { host.notify(reason instanceof Error ? reason.message : '透视图上下文已过期。'); return false }
    closeChartPanels()
    const session: PivotChartTarget = { ...captured, ...input, sourceRange: input.sourceRange ? { ...input.sourceRange } : undefined, owner,
      setOpen(open) {
        if (pivotChartContext.value !== session || open && (!current(session) || !session.owner.current())) return
        if (!open) session.owner.cancelPending()
        pivotChartPanelOpen.value = open
      },
      closed() {
        if (pivotChartContext.value !== session || pivotChartPanelOpen.value) return
        pivotChartContext.value = undefined
        pivotChartBusy.value = false
        if (session.owner.current()) restoreFocus(session)
        session.owner.revoke()
      },
      setBusy(busy) { if (pivotChartContext.value === session) pivotChartBusy.value = busy },
      ownerChanged(next) {
        if (pivotChartContext.value !== session || !current(session) || next.studio !== session.studio
          || next.standalone !== session.standalone || next.unitId !== session.unitId || next.sheetId !== session.sheetId || !next.current()) return
        session.owner.revoke(); session.owner = capturePivotTablePanelOwner(context)
      },
      applied() {
        if (pivotChartContext.value !== session || !current(session) || !session.owner.current(true)) return
        sourceRevision.value += 1
        if (session.studio) host.refresh(session.studio, session.unitId)
        session.owner = capturePivotTablePanelOwner(context)
      },
    }
    pivotChartContext.value = session
    pivotChartPanelOpen.value = true
    return true
  }

  const chartEditorPreview = computed<{ chart: ChartModel | null; error?: string }>(() => {
    sourceRevision.value
    const session = chartEditorContext.value
    if (!session) return { chart: null }
    if (!chartEditorOpen.value || !current(session)) return { chart: session.chart }
    try {
      const chart = FOffice.newAPI(session.studio).getWorkbook(session.unitId)?.getSheetBySheetId(session.sheetId)?.getChartById(session.chartId)
      if (!chart) throw new Error('图表所属的工作簿或图表已经关闭。')
      return { chart: chart.getInfo() }
    } catch (reason) { return { chart: null, error: reason instanceof Error ? reason.message : String(reason) } }
  })
  const chartEditorError = computed(() => editorError.value || chartEditorPreview.value.error || '')
  const chartEditorChart = computed(() => chartEditorPreview.value.chart)
  const chartSourceRevision = computed(() => sourceRevision.value)
  const chartEditorSheets = computed(() => {
    const session = chartEditorContext.value
    return session ? current(session) ? host.sheets() : session.sheets : []
  })
  const chartEditorSheet = computed(() => chartEditorSheets.value.find(sheet => sheet.id === chartEditorContext.value?.sheetId))
  const chartInsertSheets = computed(() => {
    const session = chartInsertContext.value
    return session ? current(session) ? host.sheets() : session.sheets : []
  })

  watch([host.studio, () => host.standalone?.(), host.unitId, host.sheetId, host.active], releaseChartPanelSessions, { flush: 'sync' })
  watch(() => host.studio(), (studio, _old, onCleanup) => {
    if (!studio) return
    const changed = (unitId: string): void => { if (unitId === host.unitId()) sourceRevision.value += 1 }
    const listeners = [
      studio.events.addEvent('CommandExecuted', event => { if (event.unitId) changed(event.unitId) }),
      studio.events.addEvent('Undo', event => { if (event.kind === 'workbook') changed(event.unitId) }),
      studio.events.addEvent('Redo', event => { if (event.kind === 'workbook') changed(event.unitId) }),
      studio.events.addEvent('SheetValueChanged', event => changed(event.workbookId)),
      studio.events.addEvent('SheetStructureChanged', event => changed(event.workbookId)),
      studio.events.addEvent('PivotTableChanged', event => changed(event.unitId)),
      studio.events.addEvent('PivotTableRendered', event => changed(event.unitId)),
      studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === host.unitId()) releaseChartPanelSessions() }),
    ]
    onCleanup(() => listeners.forEach(listener => listener.dispose()))
  }, { immediate: true })
  onScopeDispose(() => { disposed = true; releaseChartPanelSessions() })

  return { chartModalOpen, chartEditorOpen, pivotChartPanelOpen, chartInsertBusy, chartEditorBusy, chartError, chartEditorError,
    chartInsertContext, chartEditorContext, chartEditorRoute, chartEditorRouteKey, pivotChartContext, chartEditorChart, chartSourceRevision, chartEditorSheet, chartEditorSheets, chartInsertSheets,
    openInsertChart, openChartEditor, openPivotChart }
}
