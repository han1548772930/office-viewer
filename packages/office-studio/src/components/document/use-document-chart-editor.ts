import {computed,nextTick,onDeactivated,onUnmounted,ref,shallowRef,watch} from 'vue'
import type {ChartType, DocumentModel, DocumentPermissionAction} from '../../domain/model'
import type {DocumentChartData, DocumentDrawingChartDTO} from '../../domain/document-charts'
import type {DocumentAuxiliaryBlockHost} from '../../features/document/model/document-block-host'
import type {DocumentInputSession} from '../../features/document/model/document-input-session'
import {sameDocumentInputLocation} from '../../features/document/model/document-input-session'
import {sameDocumentBlockHost} from '../../features/document/model/document-block-host'
import {cloneModel} from '../../domain/serialization'
import type {DocumentCommand} from '../../features/document/commands/document-commands'
import {assertDocumentChartEditable,assertDocumentChartInsertAfterBlock} from '../../features/document/commands/document-chart-commands'
import {documentChartPermissionTargets,normalizeDocumentCharts} from '../../features/document/charts/document-chart-model'
import {documentChartReplacementPatch} from '../../features/document/charts/document-chart-settings'
import {documentChartResourceIds, documentChartsSharingData, type DocumentChartDataEditMode} from '../../features/document/charts/document-chart-resources'
import {documentId,sameTarget,type DocumentSelection} from '../../features/document/model/document-model'
import {drawingAffineFromFrame} from '../../domain/drawing-affine'
import type {DocumentPermissionContext} from '../../features/document/permissions/document-permissions'
import {assertDocumentPermission,permissionTargetsForBlock,permissionTargetsForSelection} from '../../features/document/permissions/document-permissions'
import {assertDocumentTextSelectionEditable} from '../../features/document/services/document-text-formatting'
import {equivalentModelData} from '../../platform/commands/model-equivalence'
import {documentChartUiStarterBinding,documentChartUiStarterData,documentChartUiValueFields,parseDocumentChartUiTableText} from '../../features/document/charts/document-chart-ui.ts'
import {DocumentChartDataPreparation,DOCUMENT_CHART_UI_WORKER_TEXT_THRESHOLD,type PreparedDocumentChartData} from '../../features/document/charts/document-chart-data-client.ts'
import type {ChartEditPanelRoute} from '../../features/charts/chart-edit-panel-route.ts'
import {documentChartUiRangeAtSelection,resolveDocumentChartUiTarget} from '../../api/document-chart-ui-commands.ts'
import {documentPublicBodyIndex} from '../../api/document-public-body.ts'

export interface DocumentChartEditorOpenOptions {
  type?: ChartType
  data?: DocumentChartData
  tableText?: string
  selection?: DocumentSelection
  route?: ChartEditPanelRoute
  insertAfterBlockId?: string
  assertCurrent?(): void
}
interface DocumentChartEditorEnvironment {
  model(): DocumentModel
  source(): DocumentModel
  selection(): DocumentSelection
  host(): DocumentAuxiliaryBlockHost | undefined
  session(): DocumentInputSession | undefined
  beginSession?(): DocumentInputSession | undefined
  permission(): DocumentPermissionContext
  assertHostAccess?(action: DocumentPermissionAction): void
  owner?(): object | undefined
  root?(): object | undefined
  historyGeneration?(): number | undefined
  inactive(): boolean
  execute(command: DocumentCommand, restoreFocus?: boolean): boolean
  focus(): void
  workerFactory?(): Worker
  translate?(key: string, fallback: string): string
}
export function useDocumentChartEditor(environment: DocumentChartEditorEnvironment) {
  const open = ref(false), inserting = ref(false), selectedId = ref<string>(),
    draft = shallowRef<DocumentDrawingChartDTO>(), error = ref(''), route = shallowRef<ChartEditPanelRoute>()
  const selected = computed(() => environment.model().charts?.find(chart => chart.id === selectedId.value))
  const preparingData = ref(false), dataReady = ref(true), preparationTask = shallowRef<PreparedDocumentChartData['task']>()
  const dataPreparation = new DocumentChartDataPreparation(environment.workerFactory)
  let token: ReturnType<typeof capture> | undefined, disposed = false, applying = false, requestKey: string | undefined, requestText: string | undefined
  function capture(session = environment.session(), insertionSelection = environment.selection(), insertAfterBlockId?: string) {
    const host = environment.host()
    return { source: environment.source(), session: session && cloneModel(session), userId: environment.permission().userId,
      host: host && cloneModel(host), selection: cloneModel(environment.selection()), insertionSelection: cloneModel(insertionSelection),
      owner: environment.owner?.(), root: environment.root?.(), historyGeneration: environment.historyGeneration?.(), insertAfterBlockId }
  }
  function targetEditable(id?: string, selection = environment.selection(), insertAfterBlockId?: string): boolean {
    try {
      environment.assertHostAccess?.('view')
      const model = environment.model(), permission = environment.permission()
      if (id) assertDocumentChartEditable(model, id, permission)
      else if (insertAfterBlockId) assertDocumentChartInsertAfterBlock(model, insertAfterBlockId, permission)
      else {
        if (selection.tableSelection || !sameTarget(selection.anchor, selection.focus)
          || selection.anchor.offset !== selection.focus.offset) return false
        assertDocumentTextSelectionEditable(model, selection)
        const targets = permissionTargetsForSelection(model, selection)
        for (const action of ['view', 'edit'] as const) assertDocumentPermission(model.permissionRules ?? [], permission, action, targets)
      }
      return true
    } catch { return false }
  }
  const editable = () => targetEditable(selectedId.value, token?.insertionSelection, token?.insertAfterBlockId)
  const canInsert = computed(() => {
    try {
      if (environment.inactive() || environment.host() || !targetEditable() || open.value && !inserting.value) return false
      const source = environment.source(), index = documentPublicBodyIndex(source), insertRange = documentChartUiRangeAtSelection(source, environment.selection(), index)
      return !!insertRange && !!resolveDocumentChartUiTarget(source, 'insert', { insertRange }, undefined, false, index)?.selection
    } catch { return false }
  })
  function current(): boolean {
    const latest = environment.session()
    return !!token && !disposed && !environment.inactive() && editable() && token.source === environment.source()
      && token.userId === environment.permission().userId && token.owner === environment.owner?.() && token.root === environment.root?.()
      && token.historyGeneration === environment.historyGeneration?.() && sameDocumentBlockHost(token.host, environment.host())
      && JSON.stringify(token.selection) === JSON.stringify(environment.selection())
      && (!token.session && !latest || !!token.session?.valid && !!latest?.valid && token.session.generation === latest.generation
        && token.session.modelRevision === latest.modelRevision && sameDocumentInputLocation(token.session.location, latest.location))
  }
  function assertGridAccess(action: DocumentPermissionAction): void {
    if (!open.value || !current()) throw new Error('图表或输入位置已变化，请重新打开。')
    const model = environment.model(), id = selectedId.value,
      targets = id ? documentChartPermissionTargets(model, id) : token!.insertAfterBlockId ? permissionTargetsForBlock(model, token!.insertAfterBlockId)
        : permissionTargetsForSelection(model, token!.insertionSelection)
    assertDocumentPermission(model.permissionRules ?? [], environment.permission(), action, targets)
    environment.assertHostAccess?.(action)
    if (!current()) throw new Error('图表或输入位置已变化，请重新打开。')
  }
  function sharedOwners() {
    if (!open.value || inserting.value || !selected.value) return []
    const owners = documentChartsSharingData(environment.source(), selected.value)
    // Two drawings of one chart always share that chart's resource.
    return new Set(owners.map(owner => documentChartResourceIds(owner).chartId)).size > 1 ? owners : []
  }
  function assertSharedEdit(owners: DocumentDrawingChartDTO[]): void {
    if (!owners.length) throw new RangeError('图表数据源的共享关系已变化。')
    assertGridAccess('edit')
    const model = environment.source(), permission = environment.permission()
    for (const owner of owners) {
      const targets = documentChartPermissionTargets(model, owner.id)
      for (const action of ['view', 'edit'] as const) assertDocumentPermission(model.permissionRules ?? [], permission, action, targets)
    }
  }
  const sharedData = computed(() => {
    const owners = sharedOwners()
    if (!owners.length) return undefined
    try { assertSharedEdit(owners); return { editable: true } }
    catch { return { editable: false } }
  })
  function show(id?: string, options: DocumentChartEditorOpenOptions = {}): boolean {
    if (disposed || environment.inactive()) return false
    const chart = id ? environment.model().charts?.find(chart => chart.id === id) : undefined,
      insertionSelection = options.selection ?? environment.selection()
    if (id && !chart || !targetEditable(id, insertionSelection, options.insertAfterBlockId)) return false
    const key = JSON.stringify({ id, type: options.type, data: options.data, selection: options.selection, insertAfterBlockId: options.insertAfterBlockId })
    if (open.value) {
      if (!current()) { error.value = '图表或输入位置已变化，请重新打开。'; return false }
      if (selectedId.value !== id || requestKey !== key || requestText !== options.tableText) return false
      if (options.route) route.value = cloneModel(options.route)
      return true
    }
    options.assertCurrent?.()
    if (options.data !== undefined && options.tableText !== undefined) throw new TypeError('图表数据不能同时指定矩阵与默认文字。')
    const prepareData = options.tableText !== undefined && options.tableText.length > DOCUMENT_CHART_UI_WORKER_TEXT_THRESHOLD,
      point = insertionSelection.focus, chartId = chart?.id ?? documentId('chart'), type = options.type ?? 'column',
      data = options.tableText !== undefined ? parseDocumentChartUiTableText(prepareData ? '' : options.tableText)
        : options.data ?? documentChartUiStarterData(type, environment.translate)
    selectedId.value = chart?.id; inserting.value = !chart
    const proposed: DocumentDrawingChartDTO = chart ? cloneModel(chart) : { id: chartId, type, data,
      geometry: drawingAffineFromFrame({ left: 0, top: 0, width: 480, height: 320 }),
      placement: { anchor: { paragraphId: point.cellBlockId ?? point.blockId, runId: 'pending-chart' }, wrappingStyle: 'inline',
        ...(environment.host() ? { host: environment.host() } : {}) }, legend: { visible: true, position: 'bottom' },
      ...(options.data || options.tableText !== undefined ? { categoryField: 0, valueFields: documentChartUiValueFields(data) } : documentChartUiStarterBinding(type, data)),
      xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' }, revision: 0 }
    draft.value = normalizeDocumentCharts([proposed])[0]!
    token = capture(environment.beginSession?.() ?? environment.session(), insertionSelection, options.insertAfterBlockId)
    if (!current()) { token = undefined; return false }
    options.assertCurrent?.()
    requestKey = key; requestText = options.tableText; route.value = options.route && cloneModel(options.route)
    preparationTask.value = undefined; preparingData.value = prepareData; dataReady.value = !prepareData
    error.value = ''; open.value = true
    if (prepareData) {
      const captured = token, placeholder = draft.value,
        assertCurrent = () => {
          options.assertCurrent?.()
          if (!open.value || token !== captured || draft.value !== placeholder || !current()) throw new RangeError('图表默认数据的文档或插入位置已变化。')
        }
      void dataPreparation.prepare(options.tableText!, captured.source.id ?? 'standalone-document-chart', captured.session?.modelRevision ?? 0,
        { assertCurrent }).then(result => {
          assertCurrent()
          const candidate = normalizeDocumentCharts([{ ...placeholder, data: result.data, categoryField: 0,
            valueFields: documentChartUiValueFields(result.data) }])[0]!
          assertCurrent(); draft.value = candidate; preparationTask.value = result.task; dataReady.value = true; error.value = ''
        }).catch(reason => {
          if (token === captured && open.value) error.value = reason instanceof Error ? reason.message : String(reason)
        }).finally(() => { if (token === captured) preparingData.value = false })
    }
    return true
  }
  function close(): void { open.value = false; dataPreparation.cancel(); preparingData.value = false }
  function release(): void {
    token = undefined; requestKey = undefined; requestText = undefined
    close()
    draft.value = undefined; route.value = undefined; preparationTask.value = undefined
    selectedId.value = undefined; inserting.value = false; dataReady.value = false; error.value = ''
  }
  function closed(): void {
    if (open.value || !token) return
    const captured = token
    void nextTick(() => {
      if (token !== captured || open.value) return
      const restore = current()
      release()
      if (restore && !disposed && !open.value && !environment.inactive()) environment.focus()
    })
  }
  function apply(value: DocumentDrawingChartDTO, dataEditMode?: DocumentChartDataEditMode): void {
    if (!open.value || !dataReady.value || preparingData.value || !current()) { error.value = '图表或输入位置已变化，请重新打开。'; return }
    try {
      const chart = normalizeDocumentCharts([value])[0]!
      if (chart.id !== draft.value?.id || !inserting.value && chart.id !== selectedId.value) throw new RangeError('图表编辑目标已改变。')
      if (inserting.value && !chart.data.records.length) throw new RangeError('图表数据为空，请输入数据后重试。')
      applying = true
      const point = token!.insertionSelection.focus, { anchor: _anchor, host: _host, ...placement } = chart.placement,
        previous = environment.model().charts?.find(item => item.id === chart.id)
      if (!inserting.value && !previous) throw new RangeError('图表已删除。')
      if (!inserting.value && equivalentModelData(previous, chart, ['revision'])) { open.value = false; return }
      if (dataEditMode === 'updateShared') assertSharedEdit(sharedOwners())
      const command: DocumentCommand = inserting.value
        ? { id: 'doc.command.insert-chart', standalone: !!token!.insertAfterBlockId || !token!.host && point.row === undefined && !point.cellBlockId,
          ...(token!.insertAfterBlockId ? { afterBlockId: token!.insertAfterBlockId } : {}),
          chart: { ...chart, placement: { ...placement,
          anchor: { paragraphId: point.cellBlockId ?? point.blockId, position: 'offset', offset: point.offset } } } }
        : { id: 'doc.command.update-chart', chartId: chart.id, ...(dataEditMode ? { dataEditMode } : {}),
          patch: documentChartReplacementPatch(previous!, chart) }
      if (environment.execute(command, false)) { selectedId.value = chart.id; token = capture(); open.value = false }
      else error.value = '图表操作未应用。'
    } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
    finally { applying = false }
  }
  function remove(): void {
    if (!open.value || inserting.value || !selectedId.value || applying || !current()) return
    applying = true
    try {
      if (!environment.execute({ id: 'doc.command.remove-chart', chartId: selectedId.value }, false)) {
        error.value = '图表删除未应用。'
        return
      }
      selectedId.value = undefined; token = capture(); close()
    } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
    finally { applying = false }
  }
  watch(() => [environment.source(), environment.session()?.generation, environment.permission().userId,
    environment.owner?.(), environment.root?.(), environment.historyGeneration?.(), environment.inactive()], () => {
    if (!open.value || applying || !token) return
    if (token.source.id !== environment.source().id || token.userId !== environment.permission().userId
      || token.owner !== environment.owner?.() || token.root !== environment.root?.() || environment.inactive()) release()
    else if (!current()) { dataPreparation.cancel(); preparingData.value = false; error.value = '图表或输入位置已变化，请重新打开。' }
  }, { flush: 'sync' })
  onDeactivated(release); onUnmounted(() => { disposed = true; dataPreparation.dispose(); release() })
  return { open, inserting, canInsert, selectedId, selected, draft, sharedData, error, route, current, targetEditable,
    preparingData, dataReady, preparationTask, assertGridAccess, show, close, closed, apply, remove }
}
