<script setup lang="ts">
import { computed, h, inject, nextTick, onScopeDispose, ref, shallowRef, useId, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, Modal, Select, Switch, Tabs, theme } from 'antdv-next'
import { pivotChartMemberLabel, pivotChartMemberList, togglePivotChartMembers } from '../../features/sheet-workbench/sheet-pivot-chart-members.ts'
import { randomId } from '../../api/model-utils.ts'
import type { OfficeStudio } from '../../api/office-studio'
import type { CellRange, PivotChartControls, PivotFieldArea, PivotTableOptions } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { createPivotChartDraft, createPivotChartPanelDraft, pivotChartCreateInfo, pivotChartConfigureInput, pivotChartPreviewConfig,
  readPivotChartPanelSource, readPivotChartDraftFieldItems, pivotChartFieldsFromReport, pivotChartPanelInputFromDraft,
  resetPivotChartDraftMapping, canConfigurePivotChartPanel, canViewPivotChartPanelSource,
  PIVOT_CHART_CREATION_MODES, pivotChartCreateOptions, pivotChartCreateOptionsError, setPivotChartDraftControls,
  type PivotChartCreationDraft, type PivotChartCreationMode, type PivotChartDraft, type PivotChartPanelOpenInput, type PivotChartPanelSource } from '../../features/pivot/services/pivot-chart-panel-state'
import { capturePivotTablePanelOwner, readPivotTablePanelWorkbook, type PivotTablePanelHostContext,
  type PivotTablePanelOwner, type PivotTablePanelStandaloneContext } from '../../features/pivot/services/pivot-table-panel-host.ts'
import { PIVOT_CHART_COMMANDS } from '../../features/pivot/services/pivot-chart-api-types.ts'
import { getPivotChartReport } from '../../features/pivot/services/pivot-chart-engine.ts'
import { addPivotChartDraftField, movePivotChartDraftField, removePivotChartDraftFields, setPivotChartDraftField,
  pivotChartDraftShowDataAsReport, type PivotChartDraftFieldSetting } from '../../features/pivot/services/pivot-chart-field-draft.ts'
import { getPivotShowDataAsBaseItemOptions, getPivotSourceFields } from '../../features/pivot/services/pivot-engine.ts'
import type { PivotShowDataAsBaseItemOption } from '../../features/pivot/services/pivot-show-data-as.ts'
import { preparePivotShowDataAsDraft } from '../../features/pivot/services/pivot-show-data-as-ui.ts'
import type { PivotChartFieldsConfig } from '../../features/pivot/services/pivot-chart-engine.ts'
import { chartPlacementGeometry } from '../../features/charts/chart-placement'
import type { ChartSettingsSourceLoader, ChartSettingsStatisticsLoader } from '../../features/charts/chart-settings-data'
import type { ChartSettingsDraft } from '../../features/charts/chart-settings-draft.ts'
import { useChartSettingsSource } from '../../features/charts/views/use-chart-settings-source'
import { canEditWorksheetProtection, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection'
import ChartSettingsFields from '../../features/charts/views/ChartSettingsFields.vue'
import PivotChartFieldsForm from '../../features/pivot/views/PivotChartFieldsForm.vue'
import { pivotChartValuesUiOptions, setPivotChartValuesUiDraft } from '../../features/pivot/services/pivot-values-position-ui.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'

const props = withDefaults(defineProps<{ open: boolean; studio?: OfficeStudio; workbookId?: string; sheetId: string; active?: boolean;
  standalone?: PivotTablePanelStandaloneContext; pivotTableId?: string; chartId?: string;
  sourceKind?: 'range' | 'pivotTable'; sourceSheetId?: string; sourceRange?: CellRange; initialFieldId?: string;
  createMode?: PivotChartCreationMode; pivotTableSheetId?: string; pivotTableAddress?: string; sidebar?: boolean }>(), { active: true })
const emit = defineEmits<{ 'update:open': [value: boolean]; 'busy-change': [value: boolean]; 'owner-change': [owner: PivotTablePanelOwner]; applied: [chartId: string]; closed: [] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const { token } = theme.useToken()
const fieldId = `pivot-chart-panel-${useId()}`
const draft = ref<PivotChartDraft>(createPivotChartDraft())
const panelElement = ref<HTMLElement>()
const owner = shallowRef<PivotTablePanelOwner>(), source = shallowRef<PivotChartPanelSource>()
const error = ref(''), status = ref(''), statusType = ref<'success' | 'info'>('info'), busy = ref(false), composing = ref(false)
const modelRevision = ref(0), sourceKeyRead = ref(''), activeTab = ref('fields')
const showAsValidity = ref<Record<string, boolean>>({})
const filterOpen = ref(false), filterLoading = ref(false), filterId = ref(''), filterSearch = ref(''), filterKeys = ref<string[]>([]), filterItems = ref<string[]>([]), filterError = ref('')
let disposed = false, generation = 0, busyGeneration = 0, filterGeneration = 0, compositionGeneration = 0, pendingLoad = false
let mutation: AbortController | undefined
const host: PivotTablePanelHostContext = { studio: () => props.studio, workbookId: () => props.workbookId, sheetId: () => props.sheetId,
  active: () => props.active ?? true, standalone: () => props.standalone }
const workbook = computed(() => { modelRevision.value; return readPivotTablePanelWorkbook(host) })
const panelUserId = computed(() => props.studio?.currentUserId ?? props.standalone?.read().userId ?? 'local-user')
const sourceKey = computed(() => JSON.stringify([draft.value.chartId, draft.value.sourceKind, draft.value.pivotTableId, draft.value.sourceSheetId, draft.value.sourceRange]))
const stale = computed(() => { modelRevision.value; return Boolean(owner.value && !owner.value.current()) })
const sourceReady = computed(() => Boolean(source.value && sourceKeyRead.value === sourceKey.value && workbook.value
  && canViewPivotChartPanelSource(workbook.value, source.value.report, hostSheetId.value, chart.value, panelUserId.value, draft.value.sourceKind === 'pivotTable')))
const sheets = computed(() => workbook.value?.sheets.filter(sheet => canViewWorksheetProtection(sheet, panelUserId.value)) ?? [])
const tableTargetSheets = computed(() => sheets.value.filter(sheet => canEditWorksheetProtection(sheet, panelUserId.value)))
const pivotTables = computed(() => workbook.value?.pivotTables?.filter(pivot => [pivot.source.subUnitId, pivot.anchor.subUnitId].every(id =>
  sheets.value.some(sheet => sheet.id === id))) ?? [])
const chart = computed(() => workbook.value?.charts?.find(item => item.id === draft.value.chartId))
const charts = computed(() => workbook.value?.charts?.filter(item => item.sheetId === props.sheetId && (item.pivotTableId || item.ownedPivot)
  && sheets.value.some(sheet => sheet.id === item.sheetId)) ?? [])
const hostSheetId = computed(() => chart.value?.sheetId ?? props.sheetId)
const canConfigure = computed(() => Boolean(workbook.value && canConfigurePivotChartPanel(workbook.value, source.value?.report,
  hostSheetId.value, chart.value, panelUserId.value, draft.value.sourceKind === 'pivotTable')))
const createOptionsError = computed(() => pivotChartCreateOptionsError(draft.value, workbook.value, hostSheetId.value, panelUserId.value))
const navigationDisabled = computed(() => busy.value || composing.value || stale.value || !canConfigure.value || !sourceReady.value)
const inputDisabled = computed(() => busy.value || !composing.value && (!canConfigure.value || !sourceReady.value || stale.value))
const showAsReport = computed(() => sourceReady.value && source.value ? pivotChartDraftShowDataAsReport(source.value.report, draft.value.fieldsConfig) : undefined)
const showAsInvalid = computed(() => draft.value.fieldsConfig.fields.some(field => field.area === 'value' && showAsValidity.value[field.id] === false))
const filterField = computed(() => draft.value.fieldsConfig.fields.find(field => field.id === filterId.value))
const members = computed(() => sourceReady.value ? pivotChartMemberList(filterItems.value, filterKeys.value, filterSearch.value)
  : pivotChartMemberList([], [], ''))
const filterDisabled = computed(() => !props.open || !filterOpen.value || !props.active || navigationDisabled.value
  || filterLoading.value || !!filterError.value || !filterField.value || filterField.value.area === 'value')
const panelStyle = computed(() => ({ color: token.value.colorText, backgroundColor: token.value.colorBgElevated, '--panel-border': token.value.colorBorderSecondary }))
const surfaceProps = computed(() => props.sidebar ? { role: 'complementary', 'aria-label': t('sheet.pivot-chart.insert', '数据透视图'),
  class: 'pivot-chart-sidebar', style: panelStyle.value } : { open: props.open, title: t('sheet.pivot-chart.title', '透视图'),
  width: 860, footer: null, rootStyle: panelStyle.value, mask: { closable: !composing.value && !filterOpen.value },
  keyboard: !composing.value && !filterOpen.value, closable: !composing.value, focusTriggerAfterClose: false, afterOpenChange: opened })
const sourceRevision = computed(() => JSON.stringify([modelRevision.value, owner.value?.revision, owner.value?.historyGeneration,
  panelUserId.value, sourceKeyRead.value, draft.value.fieldsConfig, draft.value.createMode, draft.value.pivotTableSheetId, draft.value.pivotTableAddress]))
const pivotOptions = computed(() => pivotTables.value.map((pivot, index) => ({ value: pivot.id,
  label: '透视表 ' + (index + 1) + ' · ' + (workbook.value?.sheets.find(sheet => sheet.id === pivot.anchor.subUnitId)?.name ?? pivot.source.sheetName) })))
const chartOptions = computed(() => [{ label: '新建透视图', value: '' }, ...charts.value.map((item, index) => ({
  label: (item.title || '透视图 ' + (index + 1)) + (item.ownedPivot ? ' · 独立报告' : ' · 关联透视表'), value: item.id,
}))])

function currentSession(current: PivotChartDraft, captured: PivotTablePanelOwner, capturedGeneration: number, published = false): boolean {
  return !disposed && props.open && draft.value === current && owner.value === captured && generation === capturedGeneration
    && props.studio === captured.studio && (props.workbookId ?? props.standalone?.read().unitId) === captured.unitId && props.sheetId === captured.sheetId
    && captured.current(published)
}
function creationSnapshot(current: PivotChartDraft): PivotChartCreationDraft {
  return { chartId: current.chartId, sourceKind: current.sourceKind, sourceSheetId: current.sourceSheetId, sourceRange: current.sourceRange,
    createMode: current.createMode, pivotTableSheetId: current.pivotTableSheetId, pivotTableAddress: current.pivotTableAddress }
}
const loadSource = computed<ChartSettingsSourceLoader>(() => {
  const current = draft.value, captured = owner.value, capturedSource = source.value, capturedGeneration = generation
  const fields = cloneModel(current.fieldsConfig), hostSheet = hostSheetId.value
  const creation = creationSnapshot(current)
  return async (config, options) => {
    if (!captured || !capturedSource || options.signal.aborted || !currentSession(current, captured, capturedGeneration)) throw new Error('透视图数据源读取已过期。')
    const pairedTable = pivotChartCreateOptions(creation, workbook.value!, hostSheet, captured.userId)?.pivotTable
    const data = await captured.readChartData(pivotChartPreviewConfig(config, fields, capturedSource, hostSheet, pairedTable),
      pairedTable?.anchor.subUnitId ?? hostSheet, options)
    if (options.signal.aborted || !currentSession(current, captured, capturedGeneration)) throw new Error('透视图数据源读取已过期。')
    return data
  }
})
const loadStatistics = computed<ChartSettingsStatisticsLoader>(() => {
  const current = draft.value, captured = owner.value, capturedSource = source.value, capturedGeneration = generation
  const fields = cloneModel(current.fieldsConfig), hostSheet = hostSheetId.value
  const creation = creationSnapshot(current)
  return async (config, options) => {
    if (!captured || !capturedSource || options.signal.aborted || !currentSession(current, captured, capturedGeneration)) throw new Error('透视图统计读取已过期。')
    const pairedTable = pivotChartCreateOptions(creation, workbook.value!, hostSheet, captured.userId)?.pivotTable
    const data = await captured.readChartStatistics(pivotChartPreviewConfig(config, fields, capturedSource, hostSheet, pairedTable),
      pairedTable?.anchor.subUnitId ?? hostSheet, options)
    if (options.signal.aborted || !currentSession(current, captured, capturedGeneration)) throw new Error('透视图统计读取已过期。')
    return data
  }
})
const { projection: preview, loading: sourceLoading, assertReady, reload } = useChartSettingsSource({
  active: () => props.open && sourceReady.value && !stale.value, draft: () => draft.value.settings,
  hostSheetId: () => hostSheetId.value, date1904: () => workbook.value?.date1904,
  sourceRevision: () => sourceRevision.value, load: () => loadSource.value, loadStatistics: () => loadStatistics.value,
})

function openInput(): PivotChartPanelOpenInput {
  return { chartId: props.chartId, pivotTableId: props.pivotTableId, sourceKind: props.sourceKind,
    sourceSheetId: props.sourceSheetId, sourceRange: props.sourceRange, createMode: props.createMode,
    pivotTableSheetId: props.pivotTableSheetId, pivotTableAddress: props.pivotTableAddress }
}
function invalidate(): void {
  mutation?.abort(); mutation = undefined; owner.value?.revoke()
  generation++; filterGeneration++; busyGeneration++; busy.value = false
  source.value = undefined; sourceKeyRead.value = ''; owner.value = undefined
  filterOpen.value = false; filterLoading.value = false; filterError.value = ''
  showAsValidity.value = {}
}
function load(input = openInput()): void {
  if (composing.value) { pendingLoad = true; return }
  invalidate(); modelRevision.value++; error.value = ''; status.value = ''
  try {
    const book = workbook.value
    if (!book) throw new Error('工作簿已经关闭。')
    const captured = capturePivotTablePanelOwner(host)
    const current = input.chartId ? book.charts?.find(item => item.id === input.chartId) : undefined
    draft.value = createPivotChartPanelDraft(book, props.sheetId, input, chartPlacementGeometry(book, current?.sheetId ?? props.sheetId))
    owner.value = captured
    emit('owner-change', captured)
    readFields()
    locateInitialField()
  } catch (reason) { error.value = message(reason) }
}
function readFields(): void {
  if (busy.value || composing.value || !owner.value) return
  error.value = ''; status.value = ''
  try {
    owner.value.context()
    const book = workbook.value
    if (!book) throw new Error('工作簿已经关闭。')
    const next = readPivotChartPanelSource(book, draft.value, props.sheetId, panelUserId.value)
    if (sourceKeyRead.value && sourceKeyRead.value !== sourceKey.value) resetPivotChartDraftMapping(draft.value)
    const existing = book.charts?.find(chart => chart.id === draft.value.chartId && chart.sheetId === hostSheetId.value)
    const report = existing ? getPivotChartReport(book, existing) : next.report
    draft.value.fieldsConfig = pivotChartFieldsFromReport(report)
    draft.value.initialFieldsConfig = cloneModel(draft.value.fieldsConfig)
    if (existing) next.fields = getPivotSourceFields(book, report)
    source.value = next; sourceKeyRead.value = sourceKey.value
  } catch (reason) { source.value = undefined; sourceKeyRead.value = ''; error.value = message(reason) }
}
function chooseChart(value: unknown): void {
  if (typeof value !== 'string' || busy.value || composing.value) return
  if (value && !charts.value.some(item => item.id === value)) { error.value = '所选透视图已被删除。'; return }
  load({ ...pivotChartPanelInputFromDraft(draft.value), chartId: value || undefined })
}
function chooseSourceKind(value: unknown): void {
  if ((value !== 'range' && value !== 'pivotTable') || draft.value.chartId || busy.value || composing.value || stale.value) return
  draft.value.sourceKind = value
  if (value === 'pivotTable') draft.value.createMode = 'chartOnly'
  if (value === 'pivotTable' && !draft.value.pivotTableId) draft.value.pivotTableId = pivotTables.value[0]?.id ?? ''
  resetPivotChartDraftMapping(draft.value)
  source.value = undefined; sourceKeyRead.value = ''
  readFields()
}
function choosePivot(value: unknown): void {
  if (typeof value !== 'string' || draft.value.chartId || busy.value || composing.value || stale.value) return
  draft.value.pivotTableId = value
  resetPivotChartDraftMapping(draft.value)
  source.value = undefined; sourceKeyRead.value = ''
  readFields()
}
function chooseCreateMode(value: unknown): void {
  if ((value !== 'chartOnly' && value !== 'withPivotTable') || draft.value.chartId || draft.value.sourceKind !== 'range'
    || busy.value || composing.value || stale.value) return
  draft.value.createMode = value; error.value = ''; status.value = ''
}
function editFields(edit: () => PivotChartFieldsConfig, composedText = false): void {
  if (busy.value || composing.value && !composedText || !composing.value && (stale.value || !canConfigure.value || !sourceReady.value)) return
  try { draft.value.fieldsConfig = edit(); error.value = ''; status.value = '' }
  catch (reason) { error.value = message(reason) }
}
function addField(id: string, area: PivotFieldArea): void {
  const info = source.value?.fields.find(item => item.fieldId === id)
  if (!info) { error.value = '所选来源字段已失效。'; return }
  editFields(() => addPivotChartDraftField(draft.value.fieldsConfig, info, area))
}
function moveField(id: string, area: PivotFieldArea, index: number): void { editFields(() => movePivotChartDraftField(draft.value.fieldsConfig, id, area, index)) }
function removeField(id: string): void { editFields(() => removePivotChartDraftFields(draft.value.fieldsConfig, [id])) }
function setField(id: string, patch: PivotChartDraftFieldSetting): void {
  const textOnly = Object.keys(patch).every(key => key === 'displayName' || key === 'format')
  editFields(() => setPivotChartDraftField(draft.value.fieldsConfig, id, patch), textOnly)
}
function readShowAsBaseItems(id: string): PivotShowDataAsBaseItemOption[] {
  const current = draft.value, captured = owner.value, currentGeneration = generation, report = showAsReport.value
  if (!captured || !report || !sourceReady.value || !currentSession(current, captured, currentGeneration)) throw new Error('基准成员读取已过期，请重新读取透视图。')
  const items = getPivotShowDataAsBaseItemOptions(workbook.value!, report, id)
  if (!sourceReady.value || !currentSession(current, captured, currentGeneration)) throw new Error('透视图基准成员读取已过期。')
  return items
}
function validateShowAsDraft(): void {
  const report = showAsReport.value
  if (!report) throw new Error('请重新读取透视图报告字段。')
  for (const field of report.fields.filter(field => field.area === 'value' && field.showDataAs)) {
    const rule = field.showDataAs!
    preparePivotShowDataAsDraft(report, rule, rule.baseItem ? readShowAsBaseItems(rule.baseFieldId) : undefined)
  }
}
function setOptions(options: Partial<PivotTableOptions>): void {
  editFields(() => {
    const current = draft.value.fieldsConfig, next = { ...cloneModel(current), options: { ...current.options, ...options } }
    if (options.valuePosition === undefined && options.valueIndex === undefined) return next
    const state = pivotChartValuesUiOptions(current)
    return setPivotChartValuesUiDraft(next, options.valuePosition ?? state.valuePosition, options.valueIndex ?? state.valueIndex ?? -1)
  })
}
function setControl(key: keyof PivotChartControls, value: unknown): void {
  if (navigationDisabled.value || typeof value !== 'boolean') return
  try { setPivotChartDraftControls(draft.value, { [key]: value }); error.value = ''; status.value = '' }
  catch (reason) { error.value = message(reason) }
}
const presentationControls = [
  { key: 'showFieldButtons', label: '显示字段按钮' }, { key: 'showExpandCollapseButtons', label: '显示展开折叠按钮' },
] as const
const tabItems = computed(() => [
  { key: 'fields', label: '字段', forceRender: true, content: h(PivotChartFieldsForm, { config: sourceReady.value || composing.value ? draft.value.fieldsConfig : { fields: [] },
    sourceFields: sourceReady.value ? source.value?.fields ?? [] : [], disabled: inputDisabled.value, navigationDisabled: navigationDisabled.value,
    showDataAsReport: showAsReport.value, loadShowDataAsBaseItems: readShowAsBaseItems, showDataAsReadable: sourceReady.value && !stale.value,
    showDataAsContextKey: JSON.stringify([generation, owner.value?.revision, owner.value?.historyGeneration, panelUserId.value]),
    onShowAsValidity: (id: string, valid: boolean) => { showAsValidity.value[id] = valid },
    onAdd: addField, onMove: moveField, onRemove: removeField, onSetting: setField, onFilter: openFilter, onOptions: setOptions }) },
  { key: 'appearance', label: '图表设置', forceRender: true, content: h('div', { class: 'pivot-chart-appearance' }, [h(ChartSettingsFields, { draft: draft.value.settings,
    'onUpdate:draft': (value: ChartSettingsDraft) => { if (!busy.value && (!stale.value || composing.value)) draft.value.settings = value },
    projection: preview.value, date1904: workbook.value?.date1904, hostSheetId: hostSheetId.value, lockedSource: true, disabled: inputDisabled.value }),
    h('div', { class: 'pivot-chart-controls', 'data-testid': 'pivot-chart-presentation-controls' }, presentationControls.map(control =>
      h(FormItem, { label: control.label }, () => h(Switch, { checked: draft.value.controls[control.key], 'aria-label': control.label,
        disabled: navigationDisabled.value, onChange: (value: unknown) => setControl(control.key, value) })))),
  ]) },
])

async function openFilter(id: string): Promise<void> {
  if (filterOpen.value || navigationDisabled.value || !owner.value || !source.value) return
  const current = draft.value, captured = owner.value, capturedSource = source.value, capturedGeneration = generation, request = ++filterGeneration
  const field = current.fieldsConfig.fields.find(item => item.id === id)
  if (!field || field.area === 'value') return
  filterId.value = id; filterOpen.value = true; filterLoading.value = true; filterError.value = ''
  filterItems.value = []; filterSearch.value = ''; filterKeys.value = [...(field.selectedItems ?? [])]
  const sameRequest = (): boolean => !disposed && props.open && filterOpen.value && request === filterGeneration
  const active = (): boolean => sameRequest() && currentSession(current, captured, capturedGeneration)
  try {
    const items = readPivotChartDraftFieldItems(workbook.value!, current, capturedSource, hostSheetId.value, id)
    if (!active()) { if (sameRequest()) filterError.value = '标签读取已过期，当前筛选草稿已保留。请关闭后重新读取。'; return }
    filterItems.value = [...new Set([...items, ...(field.selectedItems ?? [])])]
    filterKeys.value = [...(field.selectedItems ?? filterItems.value)]
  } catch (reason) { if (sameRequest()) filterError.value = message(reason) }
  finally { if (sameRequest()) filterLoading.value = false }
}
function publishFilter(patch: PivotChartDraftFieldSetting) {
  const captured = owner.value
  if (filterDisabled.value || !captured || !currentSession(draft.value, captured, generation)) return
  try {
    draft.value.fieldsConfig = setPivotChartDraftField(draft.value.fieldsConfig, filterId.value, patch)
    error.value = ''; status.value = ''
    closeFilter()
  } catch (reason) { filterError.value = message(reason) }
}
function saveFilter() {
  if (!filterKeys.value.length) return
  publishFilter({ selectedItems: filterItems.value.length === filterKeys.value.length ? undefined : filterKeys.value })
}
function closeFilter(): void {
  if (composing.value) return
  filterGeneration++; filterOpen.value = false; filterLoading.value = false
  filterItems.value = []; filterKeys.value = []; filterSearch.value = ''; filterId.value = ''; filterError.value = ''
}
function toggleMembers(targets: readonly string[], checked: boolean) {
  if (filterDisabled.value) return
  filterKeys.value = togglePivotChartMembers(filterItems.value, filterKeys.value, targets, checked)
}

async function mutate(kind: 'apply' | 'refresh' | 'remove'): Promise<void> {
  const current = draft.value, captured = owner.value, capturedGeneration = generation
  if (!props.open || busy.value || composing.value || stale.value || !canConfigure.value || !sourceReady.value || !captured || createOptionsError.value) return
  const request = ++busyGeneration, controller = new AbortController()
  mutation?.abort(); mutation = controller
  busy.value = true; error.value = ''; status.value = ''
  try {
    const context = { ...captured.context(), unitId: captured.unitId, sheetId: hostSheetId.value,
      hostSheetId: captured.sheetId, signal: controller.signal }
    let chartId = current.chartId, accepted: boolean
    // execute checks the original content owner until publication and then its
    // exact command receipt. Keep this UI session through that own publication.
    const isCurrent = () => currentSession(current, captured, capturedGeneration, true) && mutation === controller
    if (kind === 'apply') {
      validateShowAsDraft(); assertReady()
      const geometry = chartPlacementGeometry(workbook.value, hostSheetId.value)
      if (chartId) {
        accepted = await captured.execute({ id: PIVOT_CHART_COMMANDS.configure,
          input: { ...context, pivotChartId: chartId, ...pivotChartConfigureInput(current, geometry) } }, isCurrent)
      } else {
        chartId = randomId('pivot-chart')
        accepted = await captured.execute({ id: PIVOT_CHART_COMMANDS.insert, input: { ...context, pivotChartId: chartId,
          chart: pivotChartCreateInfo(current, workbook.value!, hostSheetId.value, geometry, captured.userId),
          options: pivotChartCreateOptions(current, workbook.value!, hostSheetId.value, captured.userId) } }, isCurrent)
      }
    } else {
      if (!chartId) throw new Error('请先选择已有透视图。')
      accepted = await captured.execute({ id: kind === 'remove' ? PIVOT_CHART_COMMANDS.remove : PIVOT_CHART_COMMANDS.refresh,
        input: { ...context, pivotChartId: chartId } }, isCurrent)
    }
    if (!currentSession(current, captured, capturedGeneration, true) || mutation !== controller) return
    if (!accepted) { error.value = '透视图命令未提交，当前草稿已保留。'; return }
    const changed = captured.changed()
    mutation = undefined
    load({ ...pivotChartPanelInputFromDraft(current), chartId: kind === 'remove' ? undefined : chartId })
    statusType.value = changed ? 'success' : 'info'
    status.value = changed ? kind === 'remove' ? current.sourceKind === 'pivotTable' ? '透视图已移除，关联透视表和来源数据保留。' : '透视图已移除，来源数据保留。' : kind === 'refresh' ? '透视图已刷新。'
      : current.chartId ? '透视图设置已更新。' : current.createMode === 'withPivotTable' ? '数据透视表和透视图已一起创建。' : '已创建透视图。'
      : kind === 'refresh' ? '已重新读取数据源，内容设置没有变化。' : '设置没有变化。'
    if (changed) emit('applied', chartId)
  } catch (reason) { if (currentSession(current, captured, capturedGeneration, true) && mutation === controller) error.value = message(reason) }
  finally { if (mutation === controller) mutation = undefined; if (!disposed && request === busyGeneration) busy.value = false }
}
function startComposition(): void { mutation?.abort(); compositionGeneration++; composing.value = true }
function endComposition(): void {
  const ended = compositionGeneration
  // Capture runs before Ant Input publishes its final composition text.
  void nextTick(() => {
    if (disposed || ended !== compositionGeneration) return
    composing.value = false
    if (pendingLoad) { pendingLoad = false; if (props.open) load() }
    if (!props.open) invalidate()
  })
}
function close(): void { if (!composing.value) { mutation?.abort(); closeFilter(); emit('update:open', false) } }
function locateInitialField(): void {
  const id = props.initialFieldId, current = draft.value, captured = owner.value, request = generation
  if (!id || !captured || !sourceReady.value || busy.value || composing.value) return
  activeTab.value = 'fields'
  void nextTick(() => {
    if (!currentSession(current, captured, request) || !sourceReady.value || busy.value || composing.value || props.initialFieldId !== id) return
    const card = Array.from(panelElement.value?.querySelectorAll<HTMLElement>('[data-pivot-field]') ?? [])
      .find(element => element.getAttribute('data-pivot-field') === id)
    if (!card) { error.value = '所选透视图字段已被移除，请选择当前字段。'; return }
    card.scrollIntoView({ block: 'nearest', inline: 'nearest' })
    card.querySelector<HTMLInputElement>('input[type="text"], input:not([type])')?.focus({ preventScroll: true })
  })
}
function opened(value: boolean): void { if (value) locateInitialField(); else if (!props.open) emit('closed') }
function message(reason: unknown): string { return reason instanceof Error ? reason.message : String(reason) }

watch([() => props.open, () => props.chartId, () => props.pivotTableId, () => props.sourceKind, () => props.sourceSheetId,
  () => props.sourceRange, () => props.createMode, () => props.pivotTableSheetId, () => props.pivotTableAddress,
  () => props.workbookId, () => props.sheetId, () => props.studio, () => props.standalone, () => props.active], ([open]) => {
  if (open) load()
  else if (!composing.value) invalidate()
  if (props.sidebar) void nextTick(() => opened(Boolean(open)))
}, { immediate: true })
watch(busy, value => emit('busy-change', value), { immediate: true, flush: 'sync' })
watch(() => props.initialFieldId, () => { if (props.open) locateInitialField() })
watch([() => props.studio, () => props.workbookId], ([studio, unitId], _previous, onCleanup) => {
  if (!studio) return
  const changed = (id: string): void => { if (!disposed && id === unitId) modelRevision.value++ }
  const listeners = [
    studio.events.addEvent('CommandExecuted', event => { if (event.unitId) changed(event.unitId) }),
    studio.events.addEvent('Undo', event => { if (event.kind === 'workbook') changed(event.unitId) }),
    studio.events.addEvent('Redo', event => { if (event.kind === 'workbook') changed(event.unitId) }),
    studio.events.addEvent('PivotTableChanged', event => changed(event.unitId)),
    studio.events.addEvent('PivotTableRendered', event => changed(event.unitId)),
    studio.events.addEvent('SheetValueChanged', event => changed(event.workbookId)),
    studio.events.addEvent('SheetStructureChanged', event => changed(event.workbookId)),
    studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === unitId) { changed(unitId); invalidate(); emit('update:open', false) } }),
  ]
  onCleanup(() => listeners.forEach(listener => listener.dispose()))
}, { immediate: true })
watch(() => props.studio ? undefined : props.standalone?.read(), () => {
  modelRevision.value++
  if (owner.value && !owner.value.current(true)) mutation?.abort()
}, { deep: true, flush: 'sync' })
watch(stale, value => { if (value && owner.value && !owner.value.current(true)) mutation?.abort() }, { flush: 'sync' })
onScopeDispose(() => { disposed = true; invalidate() })
</script>

<template>
  <component :is="sidebar ? 'aside' : Modal" v-show="!sidebar || open" v-bind="surfaceProps" @cancel="close">
    <header v-if="sidebar" class="pivot-chart-sidebar-header"><strong>{{ t('sheet.pivot-chart.insert', '数据透视图') }}</strong>
      <Button type="text" :aria-label="t('common.close', '关闭')" :disabled="composing" @click="close">×</Button></header>
    <div ref="panelElement">
    <Form layout="vertical" class="pivot-chart-panel" :style="panelStyle" data-testid="pivot-chart-panel" @submit.prevent="mutate('apply')"
      @compositionstart.capture="startComposition" @compositionend.capture="endComposition">
      <Alert v-if="stale" type="warning" title="内容、用户或历史已更改。当前草稿已保留，请重新读取后再应用。" show-icon>
        <template #action><Button size="small" :disabled="busy || composing" @click="load(pivotChartPanelInputFromDraft(draft))">重新读取</Button></template>
      </Alert>
      <FormItem v-if="charts.length" label="选择透视图" :html-for="`${fieldId}-chart`"><Select :id="`${fieldId}-chart`" :value="draft.chartId" :options="chartOptions" aria-label="选择透视图" :disabled="busy || composing" @change="chooseChart" /></FormItem>
      <FormItem label="透视图来源方式" :html-for="`${fieldId}-source-kind`"><Select :id="`${fieldId}-source-kind`" :value="draft.sourceKind" :options="[{ label: '区域', value: 'range' }, { label: '关联已有透视表', value: 'pivotTable' }]"
        aria-label="透视图来源方式" :disabled="busy || composing || stale || !!draft.chartId" @change="chooseSourceKind" /></FormItem>
      <template v-if="draft.sourceKind === 'range'">
        <FormItem label="透视图来源工作表" :html-for="`${fieldId}-source-sheet`"><Select :id="`${fieldId}-source-sheet`" v-model:value="draft.sourceSheetId" :options="sheets.map(sheet => ({ label: sheet.name, value: sheet.id }))" aria-label="透视图来源工作表" :disabled="busy || composing || stale || !!draft.chartId" /></FormItem>
        <FormItem label="来源区域"><Input v-model:value="draft.sourceRange" aria-label="透视图来源区域" placeholder="A1:C20" :disabled="busy || !!draft.chartId || stale && !composing" /></FormItem>
      </template>
      <FormItem v-else label="关联透视表" :html-for="`${fieldId}-report`"><Select :id="`${fieldId}-report`" :value="draft.pivotTableId" :options="pivotOptions" aria-label="关联透视表" :disabled="busy || composing || stale || !!draft.chartId" @change="choosePivot" /></FormItem>
      <template v-if="!draft.chartId && draft.sourceKind === 'range'">
        <FormItem label="透视图创建方式" :html-for="`${fieldId}-create-mode`"><Select :id="`${fieldId}-create-mode`" :value="draft.createMode" :options="[...PIVOT_CHART_CREATION_MODES]" aria-label="透视图创建方式"
          :disabled="busy || composing || stale" @change="chooseCreateMode" /></FormItem>
        <template v-if="draft.createMode === 'withPivotTable'">
          <FormItem label="配对透视表放置工作表" :html-for="`${fieldId}-target-sheet`"><Select :id="`${fieldId}-target-sheet`" v-model:value="draft.pivotTableSheetId" :options="tableTargetSheets.map(sheet => ({ label: sheet.name, value: sheet.id }))"
            aria-label="配对透视表放置工作表" :disabled="busy || composing || stale" /></FormItem>
          <FormItem label="透视表起始单元格"><Input v-model:value="draft.pivotTableAddress" aria-label="配对透视表起始单元格" placeholder="例如 A1" :disabled="inputDisabled" /></FormItem>
          <Alert v-if="createOptionsError" type="warning" :title="createOptionsError" show-icon />
        </template>
      </template>
      <Button v-if="!sourceReady" :disabled="busy || composing || stale" @click="readFields">读取来源字段</Button>
      <Alert v-if="sourceReady && !canConfigure" type="info" title="当前用户没有修改透视图或关联报告的权限。" show-icon />
      <FormItem label="放置单元格"><Input v-model:value="draft.position" aria-label="透视图放置单元格" placeholder="F2" :disabled="inputDisabled" /></FormItem>
      <Tabs :active-key="activeTab" :items="tabItems" :destroy-on-hidden="false" @change="value => { if (!composing && !busy) activeTab = value }" />
      <Alert v-if="sourceLoading" type="info" title="正在读取透视图字段草稿的数据源…" show-icon role="status" />
      <Button v-if="preview.error" :disabled="busy || composing || sourceLoading || stale" @click="reload">重新读取数据源</Button>
      <Alert v-if="error || preview.error" type="error" :title="error || preview.error" show-icon />
      <Alert v-if="status" :type="statusType" :title="status" show-icon role="status" />
      <footer>
        <Button v-if="draft.chartId" danger :disabled="navigationDisabled" @click="mutate('remove')">移除透视图</Button>
        <Button v-if="draft.chartId" :disabled="navigationDisabled" @click="mutate('refresh')">刷新透视图</Button>
        <span />
        <Button :disabled="busy || composing" @click="close">关闭</Button>
        <Button type="primary" :loading="busy" :aria-label="draft.chartId ? '应用透视图' : draft.createMode === 'withPivotTable' ? '同时创建透视表和透视图' : '创建透视图'" :disabled="navigationDisabled || sourceLoading || showAsInvalid || !!createOptionsError" @click="mutate('apply')">{{ draft.chartId ? '应用透视图' : draft.createMode === 'withPivotTable' ? '同时创建透视表和透视图' : '创建透视图' }}</Button>
      </footer>
    </Form>
    </div>
  </component>
  <Modal :open="open && filterOpen" title="标签筛选" :width="360" :footer="null" :root-style="panelStyle" :mask="{ closable: false }"
    :keyboard="!composing" :focus-trigger-after-close="true" destroy-on-hidden @cancel="closeFilter">
    <Form layout="vertical" class="pivot-chart-filter" :style="panelStyle" @submit.prevent="saveFilter" @compositionstart.capture="startComposition" @compositionend.capture="endComposition">
      <div class="pivot-member-sort">
        <Button :aria-pressed="filterField?.sort === 'ascending'" :disabled="filterDisabled" @click="publishFilter({ sort: 'ascending' })">升序</Button>
        <Button :aria-pressed="filterField?.sort === 'descending'" :disabled="filterDisabled" @click="publishFilter({ sort: 'descending' })">降序</Button>
      </div>
      <FormItem :label="null"><Input v-model:value="filterSearch" aria-label="透视图筛选标签" placeholder="搜索标签" allow-clear
        :disabled="filterLoading || !!filterError || !sourceReady || stale && !composing" /></FormItem>
      <Alert v-if="filterLoading" type="info" title="正在读取真实来源标签…" show-icon />
      <Alert v-else-if="filterError" type="error" :title="filterError" show-icon />
      <div v-else class="pivot-member-scroller" role="group" aria-label="可用标签">
        <Checkbox :checked="members.all" :indeterminate="members.partial" :disabled="filterDisabled || !members.visible.length"
          @change="toggleMembers(members.visible, !members.all)">全选</Checkbox>
        <Checkbox v-for="key in members.visible" :key="key" :checked="members.keys.has(key)" :disabled="filterDisabled"
          @change="toggleMembers([key], !members.keys.has(key))"><span class="pivot-member-label" :title="pivotChartMemberLabel(key)">{{ pivotChartMemberLabel(key) }}</span></Checkbox>
      </div>
      <div class="pivot-member-actions">
        <Button type="link" :disabled="filterDisabled || filterField?.selectedItems === undefined" @click="publishFilter({ selectedItems: undefined })">清除筛选</Button>
        <Button :disabled="composing" @click="closeFilter">取消</Button>
        <Button type="primary" :disabled="filterDisabled || !filterKeys.length" @click="saveFilter">确认</Button>
      </div>
      <Button v-if="!filterKeys.length && !filterDisabled" type="text" @click="publishFilter({ selectedItems: [] })">应用空筛选</Button>
    </Form>
  </Modal>
</template>

<style scoped>
.pivot-chart-panel { display: grid; gap: 14px; max-height: 72vh; min-width: 0; overflow-y: auto; padding-right: 8px; }
.pivot-chart-panel :deep(.ant-form-item), .pivot-chart-filter :deep(.ant-form-item) { min-width: 0; margin-bottom: 0; }
.pivot-chart-panel footer { display: flex; align-items: center; flex-wrap: wrap; gap: 8px; padding-top: 12px; border-top: 1px solid var(--panel-border); }
.pivot-chart-panel footer span { flex: 1; }
.pivot-member-sort { display: grid; grid-template-columns: 1fr 1fr; }
.pivot-member-sort [aria-pressed=true] { background: v-bind('token.colorFillSecondary'); }
.pivot-member-scroller { height: 300px; overflow-y: auto; padding: 8px; box-sizing: border-box; border: 1px solid var(--panel-border); border-radius: 8px; }
.pivot-member-scroller :deep(.ant-checkbox-wrapper) { display: flex; align-items: center; height: 28px; margin: 0 0 4px; padding-inline: 22px 4px; }
.pivot-member-label { display: block; max-width: 200px; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; }
.pivot-member-actions { display: flex; align-items: center; gap: 12px; }
.pivot-member-actions > :first-child { margin-inline-end: auto; }
.pivot-chart-filter { display: grid; gap: 12px; min-width: 0; }
.pivot-chart-appearance, .pivot-chart-controls { display: grid; gap: 14px; min-width: 0; }
.pivot-chart-controls { padding-top: 12px; border-top: 1px solid var(--panel-border); }
.pivot-chart-sidebar { display: flex; flex-direction: column; width: 100%; min-width: 0; height: 100%; }
.pivot-chart-sidebar-header { display: flex; justify-content: space-between; align-items: center; padding: 12px 16px; border-bottom: 1px solid var(--panel-border); }
.pivot-chart-sidebar > div { flex: 1; min-height: 0; overflow-y: auto; padding: 16px; }
.pivot-chart-sidebar .pivot-chart-panel { max-height: none; overflow-y: visible; padding-right: 0; }
</style>
