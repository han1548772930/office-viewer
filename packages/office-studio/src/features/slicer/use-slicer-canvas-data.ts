import { computed, onScopeDispose, ref, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { SlicerModel, WorkbookModel } from '../../domain/model.ts'
import { capturePivotTablePanelOwner, readPivotTablePanelWorkbook, type PivotTablePanelHostContext,
  type PivotTablePanelOwner, type PivotTablePanelStandaloneContext } from '../pivot/services/pivot-table-panel-host.ts'
import { SpreadsheetGeometry, type SpreadsheetRenderSheet } from '../../rendering/spreadsheet/layout.ts'
import { slicerDrawingGeometry } from './slicer-drawing.ts'
import { SlicerCanvasDataCache, sameSlicerCanvasDataOwner, type SlicerCanvasDataLoader,
  type SlicerCanvasDataOptions, type SlicerCanvasDataOwner } from './slicer-canvas-data.ts'
import { assertSlicerCanvasWindow } from './slicer-canvas-data-validation.ts'
import { slicerMemberViewport } from './slicer-member-viewport.ts'
import type { SlicerCanvasControl } from './slicer-renderer.ts'
import { SlicerConnectionError } from './slicer-connections.ts'
import { assertSlicerSourceReadPermission, assertSlicerViewPermission } from './slicer-permissions.ts'

export interface SlicerCanvasDataContext {
  studio(): OfficeStudio | undefined
  standalone?(): PivotTablePanelStandaloneContext | undefined
  unitId(): string | undefined
  sheetId(): string
  sheet(): SpreadsheetRenderSheet | undefined
  view(): unknown
  active(): boolean
}
interface RequestedWindow { start: number; count?: number }
interface Binding { owner: SlicerCanvasDataOwner; identity: string; loader: SlicerCanvasDataLoader }
interface CanvasOwner extends SlicerCanvasDataOwner { panel: PivotTablePanelOwner; workbook: WorkbookModel }

function sourceIdentity(workbook: WorkbookModel, model: SlicerModel): string {
  const cache = workbook.slicerCaches?.find(cache => cache.id === model.cacheId)
  return JSON.stringify([model.id, model.type, model.hostSheetId, model.cacheId, model.sourceFieldId,
    model.tableId, model.pivotTableId, cache?.source, cache?.options])
}

/** Vue observes ownership/windows. Source identities, filtering and member computation stay in the shared service/Worker. */
export function useSlicerCanvasData(context: SlicerCanvasDataContext, options: Omit<SlicerCanvasDataOptions, 'onChange'> = {}) {
  const changed = ref(0), sourceChanged = ref(0), requested = ref(new Map<string, RequestedWindow>()),
    cache = new SlicerCanvasDataCache({ ...options, onChange: () => { changed.value += 1 } }),
    bindings = new Map<string, Binding>()
  let previousOwner: SlicerCanvasDataOwner | undefined
  const host: PivotTablePanelHostContext = { studio: context.studio, workbookId: context.unitId,
    sheetId: context.sheetId, active: context.active, standalone: () => context.standalone?.() }
  const candidates = computed<SlicerModel[]>(() => {
    void sourceChanged.value; void context.view()
    const studio = context.studio(), unitId = context.unitId(), sheetId = context.sheetId()
    if (!unitId || studio?.isDisposed || !context.active()) return []
    const standalone = studio ? undefined : context.standalone?.()?.read()
    // Without a hosted slicer there is no source to resolve. A standalone
    // view-to-model conversion traverses every cell and must not run on each
    // selection or workbook update just to discover an empty control list.
    if (!studio && (!standalone?.active || standalone.unitId !== unitId || standalone.sheetId !== sheetId
      || !standalone.view.slicers?.some(model => model.hostSheetId === sheetId))) return []
    const workbook = readPivotTablePanelWorkbook(host), userId = studio?.currentUserId ?? standalone?.userId
    if (!workbook || !userId) return []
    if (studio && (studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook'
      || workbook.activeSheetId !== sheetId)) return []
    return (workbook.slicers ?? []).filter(model => model.hostSheetId === sheetId).flatMap(model => {
      try { assertSlicerViewPermission(workbook, model, userId, false); return [model] }
      catch (error) { if (error instanceof SlicerConnectionError) return []; throw error }
    })
  })
  watch(() => context.studio(), (studio, _old, onCleanup) => {
    if (!studio) return
    const update = (unitId?: string) => { if (!unitId || unitId === context.unitId()) sourceChanged.value += 1 }
    const listeners = [studio.events.addEvent('CommandExecuted', event => update(event.unitId)),
      studio.events.addEvent('Undo', event => update(event.unitId)), studio.events.addEvent('Redo', event => update(event.unitId)),
      studio.events.addEvent('SlicerAdded', event => update(event.unitId)), studio.events.addEvent('SlicerChanged', event => update(event.unitId)),
      studio.events.addEvent('SlicerRemoved', event => update(event.unitId)), studio.events.addEvent('PivotTableChanged', event => update(event.unitId)),
      studio.events.addEvent('PivotChartChanged', event => update(event.unitId)),
      studio.events.addEvent('WorkbookDisposed', event => update(event.workbookId)), studio.events.addEvent('LifeCycleChanged', () => update())]
    onCleanup(() => listeners.forEach(listener => listener.dispose()))
  }, { immediate: true, flush: 'sync' })

  function owner(): CanvasOwner | undefined {
    const studio = context.studio(), unitId = context.unitId(), sheetId = context.sheetId()
    if (!unitId || studio?.isDisposed || !context.active()) return undefined
    const standalone = context.standalone?.(), snapshot = studio ? undefined : standalone?.read()
    if (!studio && (!snapshot?.active || snapshot.unitId !== unitId || snapshot.sheetId !== sheetId)) return undefined
    const workbook = readPivotTablePanelWorkbook(host)
    if (!workbook || !workbook.sheets.some(sheet => sheet.id === sheetId)) return undefined
    if (studio && (studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook'
      || workbook.activeSheetId !== sheetId)) return undefined
    const panel = capturePivotTablePanelOwner(host), locale = studio?.regionalSettings.locale.value ?? snapshot!.region
    return { instance: studio ?? standalone!, model: studio ? workbook : snapshot!.view, workbook, panel,
      unitId, sheetId, revision: panel.revision, historyGeneration: panel.historyGeneration, userId: panel.userId, locale,
      assertCurrent: () => {
        panel.assertCurrent()
        if (context.unitId() !== unitId || (studio?.regionalSettings.locale.value ?? standalone!.read().region) !== locale) {
          throw new Error('切片器画布来源、区域设置或历史代次已改变。')
        }
      } }
  }
  function targetWindow(model: SlicerModel, sheet: SpreadsheetRenderSheet, value?: RequestedWindow) {
    const geometry = slicerDrawingGeometry(model, new SpreadsheetGeometry(sheet)), state = cache.state(model.id),
      viewport = slicerMemberViewport(model, geometry.width, geometry.height, state.total, value?.start ?? model.startItem ?? 0)
    return { start: viewport.start, count: value?.count ?? viewport.count }
  }
  function request(id: string, start?: number, count?: number): void {
    const model = candidates.value.find(model => model.id === id), sheet = context.sheet()
    if (!model || !sheet) return
    if (model.type === 'timeline') { cache.request(id); return }
    const before = requested.value.get(id), value: RequestedWindow = {
      start: start ?? before?.start ?? model.startItem ?? 0, count: count ?? before?.count,
    }
    try { assertSlicerCanvasWindow(value.start, value.count ?? 1, Number.MAX_SAFE_INTEGER) }
    catch { cache.request(id, value.start, value.count ?? 1); return }
    if (start !== undefined || count !== undefined) {
      if (!before || before.start !== value.start || before.count !== value.count) requested.value = new Map(requested.value).set(id, value)
    }
    const target = targetWindow(model, sheet, value)
    cache.request(id, target.start, target.count)
  }
  watch(() => {
    void sourceChanged.value; void context.view()
    const models = candidates.value, current = models.length ? owner() : undefined
    return { current, models, sheet: context.sheet() }
  }, ({ current, models }) => {
    if (!sameSlicerCanvasDataOwner(current, previousOwner)) { requested.value = new Map(); bindings.clear() }
    previousOwner = current
    cache.reset(current)
    const ids = new Set(models.map(model => model.id))
    cache.retain(ids)
    for (const id of [...bindings.keys()]) if (!ids.has(id)) bindings.delete(id)
    if ([...requested.value.keys()].some(id => !ids.has(id))) requested.value = new Map([...requested.value].filter(([id]) => ids.has(id)))
    if (!current) return
    for (const model of models) {
      const identity = sourceIdentity(current.workbook, model), before = bindings.get(model.id)
      if (!before || before.identity !== identity || !sameSlicerCanvasDataOwner(before.owner, current)) {
        const loader: SlicerCanvasDataLoader = { members: (start, count, signal) => current.panel.readSlicerMembers(model.id, { start, count, signal }),
          metadata: signal => current.panel.readSlicerMetadata(model.id, signal), assertCurrent: () => {
            current.assertCurrent()
            const workbook = current.panel.getWorkbook(), hosted = workbook.slicers?.find(candidate => candidate.id === model.id)
            if (!hosted || hosted.hostSheetId !== current.sheetId || sourceIdentity(workbook, hosted) !== identity) {
              throw new Error('切片器绘图宿主或绑定来源已改变。')
            }
            assertSlicerSourceReadPermission(workbook, hosted, current.userId)
          } }
        bindings.set(model.id, { owner: current, identity, loader })
        cache.bind(model.id, model.type, loader)
      }
      request(model.id)
    }
  }, { immediate: true, flush: 'sync' })

  // A first result can clamp a persisted/preview start against the real total.
  // Stable bindings and idempotent request avoid replacing the loader or causing an update loop.
  watch(changed, () => { for (const model of candidates.value) request(model.id) }, { flush: 'post' })
  const controls = computed<SlicerCanvasControl[]>(() => {
    void changed.value
    const sheet = context.sheet()
    if (!sheet) return []
    return candidates.value.map(model => {
      const state = cache.state(model.id)
      if (model.type === 'timeline') return { model, items: [], timeline: state.metadata?.timeline ?? { interactive: false }, dataStatus: state }
      const target = targetWindow(model, sheet, requested.value.get(model.id)), window = state.error ? undefined : cache.read(model.id, target.start, target.count)
      return { model, items: [], memberWindow: window ?? { start: target.start, total: state.total ?? 0, items: [] }, dataStatus: state }
    })
  })
  function retry(id: string): void { cache.retry(id) }
  onScopeDispose(() => { cache.dispose(); bindings.clear(); requested.value = new Map() })
  return { controls, request, retry }
}
