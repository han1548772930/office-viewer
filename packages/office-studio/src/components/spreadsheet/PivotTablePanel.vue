<script setup lang="ts">
import '../../platform/ribbon/office-menu-popup.css'
import { Alert, Button, Checkbox, Dropdown, Form, FormItem, Input, Modal, RadioGroup, Segmented, Select, Switch, theme } from 'antdv-next'
import { computed, inject, nextTick, onScopeDispose, ref, shallowRef, useId, watch } from 'vue'
import { ChevronDown, Ellipsis, Grid2X2, GripVertical, Search, X } from 'lucide-vue-next'
import type { OfficeStudio } from '../../api/office-studio'
import type { CellRange, PivotAggregation, PivotDateGroupingMode, PivotFieldArea, PivotShowDataAsInfo, PivotTableOptions, PivotValuePosition } from '../../domain/model'
import {
  CONFIGURE_PIVOT_COMMAND, createPivotPanelDraft, pivotRangeAddress, preparePivotPanelInput,
  readPivotPanelSourceFields, pivotPanelDraftReport, type PivotPanelDraft, type PivotPanelField,
} from '../../features/pivot/services/pivot-panel-state'
import PivotFieldToolsDialog from '../../features/pivot/views/PivotFieldToolsDialog.vue'
import { OfficeTranslatorKey, useOfficeRegion } from '../../i18n/office-i18n'
import type { PivotFieldToolChange } from '../../features/pivot/services/pivot-field-tools'
import { formatSheetValue, SHEET_NUMBER_FORMATS } from '../../features/sheet-workbench/sheet-number-format'
import { capturePivotTablePanelOwner, readPivotTablePanelWorkbook, type PivotTablePanelOwner,
  type PivotTablePanelStandaloneContext } from '../../features/pivot/services/pivot-table-panel-host.ts'
import type { PivotTablePanelCommand } from '../../features/pivot/services/pivot-table-panel-commands.ts'
import { assertPivotReportEditPermission, assertPivotReportReadPermission } from '../../features/pivot/services/pivot-report-permissions.ts'
import { getPivotShowDataAsBaseItemOptions } from '../../features/pivot/services/pivot-engine.ts'
import type { PivotShowDataAsBaseItemOption } from '../../features/pivot/services/pivot-show-data-as.ts'
import { createPivotShowDataAsDraft, preparePivotShowDataAsDraft } from '../../features/pivot/services/pivot-show-data-as-ui.ts'
import PivotShowDataAsFields from '../../features/pivot/views/PivotShowDataAsFields.vue'
import PivotChartFieldFilterPopup from '../../features/pivot/views/PivotChartFieldFilterPopup.vue'
import { usePivotTableFieldFilter } from '../../features/pivot/views/use-pivot-table-field-filter.ts'
import { pivotTableFieldFilterDraftCompatible, setPivotTablePanelMultipleFilters, synchronizePivotTableFieldFilterDraft,
  type PivotTableFieldFilterAction } from '../../features/pivot/services/pivot-table-field-filter-state.ts'
import type { PivotChartFieldButtonAction } from '../../features/pivot/services/pivot-chart-field-button-state.ts'
import { adjustPivotTableValuesUiFieldEdit, pivotTableValuesUiFieldOrder, pivotValuesUiEntries, readPivotValuesUiState,
  setPivotTableValuesUiDraft } from '../../features/pivot/services/pivot-values-position-ui.ts'
import PivotValuesFieldCard from '../../features/pivot/views/PivotValuesFieldCard.vue'
import PivotValuesPositionFields from '../../features/pivot/views/PivotValuesPositionFields.vue'
import { PIVOT_CHART_COMMANDS } from '../../features/pivot/services/pivot-chart-api-types.ts'
import { readSheetPivotTablePanelSourceFields, sheetPivotDimension, sheetPivotHiddenFilter, sheetPivotTablePanelSourceChecked } from '../../features/pivot/services/sheet-pivot-table-panel-draft.ts'
import { prepareSheetPivotTablePanelSource, sheetPivotTablePanelSourceReference } from '../../features/pivot/services/sheet-pivot-table-ui.ts'
import { readPivotTableSourceFields } from '../../features/pivot/services/pivot-table-configuration.ts'
import PivotTableConfigFields from './PivotTableConfigFields.vue'

const props = withDefaults(defineProps<{ open: boolean; studio?: OfficeStudio; workbookId?: string; sheetId: string; sourceRange: string;
  active?: boolean; standalone?: PivotTablePanelStandaloneContext; pivotTableId?: string; sidebar?: boolean;
  pickSource?: (reference: string) => Promise<string | undefined> }>(), { active: true })
interface PivotPanelChange { pivotId: string; sheetId: string; outputRange?: CellRange }
const emit = defineEmits<{
  'update:open': [open: boolean]
  created: [result: PivotPanelChange]
  updated: [result: PivotPanelChange]
  settings: [pivotTableId: string]
  'busy-change': [busy: boolean]
}>()
const hostContext = { studio: () => props.studio, workbookId: () => props.workbookId, sheetId: () => props.sheetId,
  active: () => props.open && props.active !== false, standalone: () => props.standalone }
const captureOwner = () => capturePivotTablePanelOwner(hostContext)
const pivotChartPanelOwnerCurrent = (captured: PivotTablePanelOwner, published = false) => captured.current(published)
const pivotChartPanelOwnerContext = (captured: PivotTablePanelOwner) => captured.context()
const modelRevision = ref(0), owner = shallowRef<PivotTablePanelOwner>(), composing = ref(false)
const workbook = computed(() => { modelRevision.value; return readPivotTablePanelWorkbook(hostContext) })
const draft = ref<PivotPanelDraft | null>(null), selectedId = ref(''), error = ref(''), status = ref(''), busy = ref(false)
const loadedSource = ref(''), fieldSearch = ref('')
const sidebarMode = ref<string | number>('fields'), sourceReference = ref(''), sourcePickBusy = ref(false)
const dateGroupingRequest = shallowRef<{ mode: PivotDateGroupingMode; owner: PivotTablePanelOwner; draft: PivotPanelDraft; signature: string }>()
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const t = (key: string, fallback: string) => translate(`sheets-pivot-ui.${key}`, fallback)
const sidebarModes = computed(() => [{ value: 'fields', label: t('fieldPanel', '字段配置') }, { value: 'config', label: t('configPanel', '高级配置') }])
const sourceMenuId = ref('')
const draggedFieldId = ref('')
let dragSession: { draft: PivotPanelDraft; owner: PivotTablePanelOwner; generation: number; signature: string } | undefined
function endFieldDrag() {
  dragSession = undefined
  draggedFieldId.value = ''
  draggedSourceField.value = false
}
function sourceMenuOpen(id: string, opened: boolean) {
  if (!opened) { if (sourceMenuId.value === id) sourceMenuId.value = ''; return }
  if (!panelNavigationDisabled.value && !panelStale.value && !settingsFieldId.value && (!props.sidebar || settingsEditable.value)) sourceMenuId.value = id
}
watch(fieldSearch, () => { sourceMenuId.value = '' })
const draggedSourceField = ref(false)
const draggedValues = shallowRef<{ draft: PivotPanelDraft; owner: PivotTablePanelOwner; generation: number; signature: string }>()
const settingsFieldId = ref(''), panelElement = ref<HTMLElement>()
const fieldDisplayName = ref(''), fieldAggregation = ref<PivotAggregation>('sum'), fieldFormat = ref('')
const fieldDialogBusy = ref(false)
const settingsBusy = ref(false), settingsMode = ref<'all' | 'showDataAs'>('all'), fieldShowDataAs = ref<PivotShowDataAsInfo | null>(null), fieldShowAsValid = ref(true)
interface FieldSettingsSession { draft: PivotPanelDraft; owner: PivotTablePanelOwner; pivotId: string; fieldId: string; signature: string; generation: number }
const settingsSession = shallowRef<FieldSettingsSession>()
const settingsFocus = shallowRef<{ fieldId: string; owner: PivotTablePanelOwner; draft: PivotPanelDraft }>()
const settingsCommand = shallowRef<AbortController>(), fieldCommand = shallowRef<AbortController>()
interface PanelCommandSession {
  draft: PivotPanelDraft; owner: PivotTablePanelOwner; pivotId: string; signature: string; generation: number; controller: AbortController
}
const panelCommand = shallowRef<PanelCommandSession>()
let disposed = false, panelGeneration = 0, settingsGeneration = 0, settingsRequest = 0, fieldActionRequest = 0, compositionGeneration = 0, pendingLoad: string | undefined
const { token } = theme.useToken()
const fieldId = `pivot-table-panel-${useId()}`
const panelStyle = computed(() => ({ color: token.value.colorText, backgroundColor: token.value.colorBgElevated,
  '--pivot-border': token.value.colorBorder, '--pivot-surface': token.value.colorFillAlter, '--pivot-text': token.value.colorText,
  '--pivot-secondary': token.value.colorTextSecondary, '--pivot-muted': token.value.colorTextTertiary, '--pivot-hover': token.value.colorFillSecondary,
  '--pivot-error': token.value.colorError, '--pivot-error-bg': token.value.colorErrorBg, '--pivot-success': token.value.colorSuccess }))
const surfaceProps = computed(() => props.sidebar ? { role: 'complementary', 'aria-label': t('title', '数据透视表'),
  class: 'pivot-table-sidebar', style: panelStyle.value } : { open: props.open, title: '数据透视表', width: 820, footer: null,
  rootStyle: panelStyle.value, mask: { closable: !panelCloseDisabled.value },
  keyboard: !panelCloseDisabled.value && !settingsFieldId.value && !numberFormatOpen.value, closable: !panelCloseDisabled.value })
const panelStale = computed(() => { modelRevision.value; return Boolean(owner.value && !pivotChartPanelOwnerCurrent(owner.value)) })
const panelUserId = computed(() => props.studio?.currentUserId ?? props.standalone?.read().userId ?? '')
const settingsDialogBusy = computed(() => fieldDialogBusy.value || settingsBusy.value || filterBusy.value)
const panelNavigationDisabled = computed(() => busy.value || sourcePickBusy.value || !!dateGroupingRequest.value || fieldDialogBusy.value || settingsBusy.value || composing.value || filterOpen.value || filterComposing.value)
const panelCloseDisabled = computed(() => sourcePickBusy.value || !!dateGroupingRequest.value || fieldDialogBusy.value || settingsBusy.value || composing.value || filterOpen.value || filterComposing.value)
const toolsFieldId = ref(''), toolsKind = ref<'filter' | 'group'>('filter')
const numberFormatOpen = ref(false), numberFormatDraft = ref('')
const toolsField = computed(() => selectedPivot.value?.fields.find(field => field.id === toolsFieldId.value))
const toolsDateSupported = computed(() => {
  if (!toolsField.value || !settingsReadable.value) return false
  try { return owner.value?.getFilterConditions(selectedId.value, toolsField.value.id).capabilities.supportsDateFilter === true }
  catch { return false }
})
const numberFormatOptions = Object.entries(SHEET_NUMBER_FORMATS).map(([value, pattern]) => ({ value: pattern, label: ({ general: '常规', number: '数值', currency: '货币', accounting: '会计', percent: '百分比', date: '日期', time: '时间', datetime: '日期时间', text: '文本' } as Record<string, string>)[value] ?? value }))
const region = useOfficeRegion()
const numberFormatPreview = computed(() => formatSheetValue(1234.56, numberFormatDraft.value, workbook.value?.date1904, region.value) ?? '此自定义格式将按原样保存在值字段中')
const aggregationOptions: Array<{ label: string; value: PivotAggregation }> = [
  { label: '平均值', value: 'average' }, { label: '计数', value: 'count' }, { label: '数值计数', value: 'countNums' },
  { label: '最大值', value: 'max' }, { label: '最小值', value: 'min' }, { label: '乘积', value: 'product' },
  { label: '标准偏差', value: 'stdDev' }, { label: '总体标准偏差', value: 'stdDevp' }, { label: '求和', value: 'sum' },
  { label: '方差', value: 'var' }, { label: '总体方差', value: 'varp' },
]
const sheetOptions = computed(() => (workbook.value?.sheets ?? []).filter(sheet => sheet.visible !== false).map(sheet => ({ label: sheet.name, value: sheet.id })))
const pivotOptions = computed(() => [{ label: '新建数据透视表', value: '' }, ...(workbook.value?.pivotTables ?? []).map((pivot, index) => ({ label: `${pivot.name ?? `数据透视表 ${index + 1}`} · ${workbook.value?.sheets.find(sheet => sheet.id === pivot.anchor.subUnitId)?.name ?? ''}!${pivotRangeAddress({ startRow: pivot.anchor.row, endRow: pivot.anchor.row, startCol: pivot.anchor.col, endCol: pivot.anchor.col })}`, value: pivot.id }))])
const selectedPivot = computed(() => workbook.value?.pivotTables?.find(pivot => pivot.id === selectedId.value))
const sourceKey = computed(() => draft.value ? `${draft.value.sourceSheetId}\n${draft.value.sourceRange.trim().toUpperCase()}` : '')
const fieldsStale = computed(() => sourceKey.value !== loadedSource.value)
const filteredFields = computed(() => draft.value ? props.sidebar ? readSheetPivotTablePanelSourceFields(draft.value, fieldSearch.value)
  : draft.value.fields.filter(field => field.fieldName.toLocaleLowerCase().includes(fieldSearch.value.toLocaleLowerCase())) : [])
const visibleFields = computed(() => filteredFields.value)
const valuesState = computed(() => readPivotValuesUiState(draft.value?.options ?? { valuePosition: 'column' }, draft.value ? pivotTableValuesUiFieldOrder(draft.value) : []))
const fieldAreas = computed(() => [
  { area: 'filter' as const, label: '筛选', fields: draft.value?.fields.filter(field => field.area === 'filter') ?? [] },
  { area: 'column' as const, label: '列', fields: draft.value?.fields.filter(field => field.area === 'column') ?? [] },
  { area: 'row' as const, label: '行', fields: draft.value?.fields.filter(field => field.area === 'row') ?? [] },
  { area: 'value' as const, label: '值', fields: draft.value?.fields.filter(field => field.area === 'value') ?? [] },
].map(area => ({ ...area, entries: pivotValuesUiEntries(area.fields, valuesState.value, area.area) })))
const settingsField = computed(() => draft.value?.fields.find(field => field.fieldId === settingsFieldId.value))
const history = computed(() => { modelRevision.value; return owner.value?.history() })
const settingsReport = computed(() => {
  if (props.sidebar) return selectedPivot.value
  if (!workbook.value || !draft.value || fieldsStale.value) return undefined
  try { return pivotPanelDraftReport(workbook.value, draft.value) } catch { return undefined }
})
const settingsReadable = computed(() => {
  if (!workbook.value || !settingsReport.value) return false
  try {
    if (selectedPivot.value) assertPivotReportReadPermission(workbook.value, selectedPivot.value, panelUserId.value)
    assertPivotReportReadPermission(workbook.value, settingsReport.value, panelUserId.value)
    return true
  } catch { return false }
})
const settingsEditable = computed(() => {
  if (props.studio?.isReadOnly || !settingsReadable.value || !workbook.value || !settingsReport.value) return false
  try {
    if (selectedPivot.value) assertPivotReportEditPermission(workbook.value, selectedPivot.value, panelUserId.value)
    assertPivotReportEditPermission(workbook.value, settingsReport.value, panelUserId.value)
    return true
  } catch { return false }
})
const directFieldSetting = computed(() => {
  const report = settingsReport.value, committed = selectedPivot.value
  if (!report || !committed || fieldsStale.value || JSON.stringify(report.source) !== JSON.stringify(committed.source)
    || report.anchor.subUnitId !== committed.anchor.subUnitId || report.anchor.row !== committed.anchor.row || report.anchor.col !== committed.anchor.col) return false
  const fields = (items: typeof report.fields) => items.map(field => [field.id, field.sourceColumn, field.area, field.position])
  return JSON.stringify(fields(report.fields)) === JSON.stringify(fields(committed.fields))
})
const settingsHostError = computed(() => directFieldSetting.value && selectedPivot.value?.anchor.subUnitId !== props.sheetId
  ? '请切换到透视表所在工作表后设置值字段。' : '')
const settingsDisabled = computed(() => settingsDialogBusy.value || composing.value || panelStale.value || !settingsEditable.value || Boolean(settingsHostError.value))

const filters = usePivotTableFieldFilter({
  get studio() { return props.studio }, get unitId() { return workbook.value?.id }, get sheetId() { return props.sheetId },
  get pivotId() { return selectedId.value }, get panelDraft() { return draft.value }, get owner() { return owner.value },
  get active() { return hostContext.active() }, get sourceReady() { return !fieldsStale.value },
  get busy() { return busy.value || fieldDialogBusy.value || settingsBusy.value || composing.value },
  restoreFocus: focusFilterField, applied: fieldFilterApplied,
})
const { field: filterButton, fieldId: filterFieldId, draft: filterDraft, conditions: filterConditions, isOpen: filterOpen,
  loading: filterLoading, busy: filterBusy, composing: filterComposing, stale: filterStale, error: filterError,
  readable: filterReadable, navigationDisabled: filterNavigationDisabled, editDisabled: filterEditDisabled } = filters

function focusFilterField(fieldId: string): void {
  if (!props.open || disposed || composing.value || filterComposing.value || panelStale.value) return
  const card = Array.from(panelElement.value?.querySelectorAll<HTMLElement>('.pivot-field[data-field-id]') ?? [])
    .find(card => card.getAttribute('data-field-id') === fieldId)
  card?.querySelector<HTMLButtonElement>('button:not([disabled])')?.focus({ preventScroll: true })
}
function fieldFilterApplied(fieldId: string, action: PivotTableFieldFilterAction, changed: boolean): void {
  const current = draft.value, report = selectedPivot.value, captured = owner.value
  if (!current || !report || !captured || !pivotChartPanelOwnerCurrent(captured, true)) return
  synchronizePivotTableFieldFilterDraft(current, report, fieldId, action)
  owner.value = captureOwner()
  error.value = ''; status.value = changed ? action === 'sortAscending' || action === 'sortDescending' || action === 'clearSort'
    ? '透视字段排序已应用。' : '透视字段筛选已应用。' : '设置没有变化。'
  if (changed) reportChange(report.id)
}
function filterAction(action: PivotChartFieldButtonAction): void { if (action !== 'remove') void filters.mutate(action) }
function setAllowMultipleFilters(value: unknown): void {
  if (!draft.value || typeof value !== 'boolean' || panelNavigationDisabled.value || panelStale.value || !settingsEditable.value) return
  if (props.sidebar) { void setSidebarOptions({ allowMultipleFilters: value }); return }
  setPivotTablePanelMultipleFilters(draft.value, value)
  publishSidebarDraft()
}
function setValuesPosition(position: PivotValuePosition, index: number): void {
  if (!draft.value || panelNavigationDisabled.value || panelStale.value || !settingsEditable.value) return
  if (props.sidebar) { void setSidebarOptions({ valuePosition: position, valueIndex: index }); return }
  try { setPivotTableValuesUiDraft(draft.value, position, index); error.value = ''; status.value = ''; publishSidebarDraft() }
  catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function editFieldDraft(fieldId: string, edit: () => void): void {
  const current = draft.value
  if (!current) return
  const previous = pivotTableValuesUiFieldOrder(current)
  edit(); adjustPivotTableValuesUiFieldEdit(current, previous, fieldId)
  publishSidebarDraft()
}
function publishSidebarDraft(): void {
  if (props.sidebar && selectedId.value && props.open && !composing.value && settingsEditable.value) void applyConfiguration()
}
watch(filterError, value => { if (value && !filterOpen.value) error.value = value })

function settingsSignature(current: PivotPanelDraft): string { return JSON.stringify([current.pivotId, current.sourceSheetId, current.sourceRange, current.targetSheetId, current.targetAddress, current.fields]) }
function settingsCurrent(captured: FieldSettingsSession, published = false): boolean {
  return !disposed && props.open && settingsSession.value === captured && draft.value === captured.draft && selectedId.value === captured.pivotId
    && settingsFieldId.value === captured.fieldId && captured.generation === settingsGeneration
    && props.studio === captured.owner.studio && workbook.value?.id === captured.owner.unitId && props.sheetId === captured.owner.sheetId
    && settingsSignature(captured.draft) === captured.signature && pivotChartPanelOwnerCurrent(captured.owner, published)
}
function closeSettings(): void {
  if (settingsBusy.value || composing.value) return
  if (settingsFieldId.value && owner.value && draft.value && !panelStale.value) {
    settingsFocus.value = { fieldId: settingsFieldId.value, owner: owner.value, draft: draft.value }
  }
  settingsGeneration++; settingsRequest++; settingsSession.value = undefined; settingsFieldId.value = ''; numberFormatOpen.value = false
}
function settingsOpened(opened: boolean): void {
  if (opened) return
  const captured = settingsFocus.value; settingsFocus.value = undefined
  if (captured && !disposed && !settingsFieldId.value && owner.value === captured.owner && draft.value === captured.draft) focusFilterField(captured.fieldId)
}

function loadDraft(pivotId = '') {
  cancelPanelCommand()
  cancelFieldCommands()
  if (composing.value || filterComposing.value) { pendingLoad = pivotId; return }
  filters.close(false)
  draggedValues.value = undefined
  endFieldDrag(); sourceMenuId.value = ''; draggedValues.value = undefined
  panelGeneration++; settingsGeneration++; settingsRequest++; fieldActionRequest++; settingsBusy.value = false; settingsSession.value = undefined; owner.value?.revoke(); owner.value = undefined
  const model = workbook.value
  const search = props.sidebar && selectedId.value === pivotId ? fieldSearch.value : ''
  error.value = ''; status.value = ''; selectedId.value = pivotId; fieldSearch.value = search
  settingsFieldId.value = ''; toolsFieldId.value = ''; numberFormatOpen.value = false; fieldDialogBusy.value = false
  if (!model) { draft.value = null; error.value = '当前工作台尚未连接工作簿命令接口。'; return }
  if (props.sidebar && (!pivotId || !model.pivotTables?.some(report => report.id === pivotId && report.anchor.subUnitId === props.sheetId))) {
    draft.value = null; error.value = '当前数据透视表已被删除或移到其他工作表。'; return
  }
  draft.value = createPivotPanelDraft(model, props.sheetId, props.sourceRange, pivotId)
  const report = model.pivotTables?.find(item => item.id === pivotId)
  sourceReference.value = report ? sheetPivotTablePanelSourceReference(model, report) : ''
  sourcePickBusy.value = false; dateGroupingRequest.value = undefined
  loadedSource.value = sourceKey.value
  try { owner.value = captureOwner() }
  catch { error.value = '透视表面板已离开原工作簿或工作表，请重新打开。' }
}
watch([() => props.open, () => props.studio, () => props.workbookId, () => props.sheetId, () => props.standalone, () => props.active,
  () => props.pivotTableId, () => props.sidebar], ([open]) => {
  cancelPanelCommand()
  cancelFieldCommands()
  if (open) loadDraft(props.pivotTableId ?? '')
  else if (!composing.value && !filterComposing.value) { filters.close(false); panelGeneration++; settingsGeneration++; settingsRequest++; fieldActionRequest++;
    settingsSession.value = undefined; settingsBusy.value = false; settingsFieldId.value = ''; toolsFieldId.value = ''; numberFormatOpen.value = false; owner.value = undefined }
}, { immediate: true, flush: 'sync' })
function loadFields() {
  if (!draft.value || !workbook.value || panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) return
  try {
    const previousOrder = pivotTableValuesUiFieldOrder(draft.value)
    const previous = draft.value.fields
    const next = readPivotPanelSourceFields(workbook.value, draft.value.sourceSheetId, draft.value.sourceRange, selectedPivot.value)
    draft.value.fields = fieldsStale.value ? next : next.flatMap(field => {
      const retained = previous.filter(candidate => candidate.sourceColumn === field.sourceColumn)
      return retained.length ? retained.map(candidate => ({ ...field, ...candidate, fieldName: field.fieldName })) : [field]
    })
    adjustPivotTableValuesUiFieldEdit(draft.value, previousOrder)
    loadedSource.value = sourceKey.value; error.value = ''; status.value = `已读取 ${next.length} 个字段，请选择行、列和汇总值。`
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function removeField(fieldId: string) {
  if (panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) return
  const fields = draft.value?.fields
  if (!fields) return
  if (props.sidebar) { void removeSidebarFields([fieldId]); return }
  const field = fields.find(candidate => candidate.fieldId === fieldId)
  if (field) editFieldDraft(fieldId, () => { field.area = 'unused'; field.showDataAs = null })
}
function toggleField(fieldId: string, checked: boolean) {
  if (panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) return
  const field = draft.value?.fields.find(candidate => candidate.fieldId === fieldId)
  if (!field) return
  if (props.sidebar) {
    if (!checked) {
      const ids = selectedPivot.value?.fields.filter(item => item.sourceColumn === field.sourceColumn
        && (field.sourceFieldId === undefined || item.sourceFieldId === undefined || item.sourceFieldId === field.sourceFieldId)).map(item => item.id) ?? []
      void removeSidebarFields(ids)
    } else {
      const model = workbook.value, report = selectedPivot.value
      if (!model || !report || !settingsReadable.value) return
      const type = readPivotTableSourceFields(model, report).find(item => item.sourceColumn === field.sourceColumn)?.fieldDataType
      void addSidebarSourceField(field, type === 2 ? 'value' : 'row')
    }
    return
  }
  if (!checked) { editFieldDraft(fieldId, () => { field.area = 'unused'; field.showDataAs = null }); return }
  const source = workbook.value?.sheets.find(sheet => sheet.id === draft.value?.sourceSheetId)
  const rowNumbers = [...(draft.value?.sourceRange.matchAll(/\$?[A-Z]+\$?(\d+)/gi) ?? [])].map(match => Number(match[1]) - 1)
  const firstRow = rowNumbers[0] ?? 0, lastRow = rowNumbers.at(-1) ?? firstRow
  let foundNumber = false, foundOther = false
  for (let row = firstRow + 1; source && row <= lastRow; row++) {
    const value = source.cells[`${row}:${field.sourceColumn}`]?.value
    if (value == null || value === '') continue
    if (typeof value === 'number' && Number.isFinite(value)) foundNumber = true
    else foundOther = true
  }
  editFieldDraft(fieldId, () => { field.area = foundNumber && !foundOther ? 'value' : 'row' })
}
function fieldMenu(field: PivotPanelField) {
  const committed = selectedPivot.value?.fields.find(candidate => candidate.id === field.fieldId)
  const editableLabel = committed && draft.value && workbook.value && !fieldsStale.value
    && pivotTableFieldFilterDraftCompatible(workbook.value, draft.value, selectedId.value, field.fieldId)
  const items = [
    { key: 'remove', label: t('removeField', '移除字段'), danger: true },
    ...(editableLabel ? [{ key: 'filter', label: t('filterField', '筛选字段'), disabled: !settingsReadable.value },
      { key: 'value-filter', label: '值筛选', disabled: !settingsEditable.value }, { key: 'group', label: '分组', disabled: !settingsEditable.value }] : []),
    ...(field.area === 'value' ? [{ key: 'settings', label: t('fieldSettings', '字段设置') }, { key: 'show-data-as', label: '值显示方式' }] : []),
    { key: 'up', label: t('mobile.moveUp', '上移'), disabled: draft.value?.fields.filter(candidate => candidate.area === field.area).at(0)?.fieldId === field.fieldId },
    { key: 'down', label: t('mobile.moveDown', '下移'), disabled: draft.value?.fields.filter(candidate => candidate.area === field.area).at(-1)?.fieldId === field.fieldId },
    ...(['filter', 'column', 'row', 'value'] as const).filter(area => area !== field.area).map(area => ({ key: `move-${area}`,
      label: t(`mobile.moveTo${{ filter: 'Filter', column: 'Column', row: 'Row', value: 'Value' }[area]}`, `移动到${{ filter: '筛选', column: '列', row: '行', value: '值' }[area]}`) })),
  ]
  return {
    items,
    onClick: ({ key }: { key: string | number }) => {
      if (panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) return
      if (key === 'remove') removeField(field.fieldId)
      else if (key === 'filter') openFieldFilter(field.fieldId)
      else if (key === 'settings') openFieldSettings(field.fieldId)
      else if (key === 'show-data-as') openFieldSettings(field.fieldId, 'showDataAs')
      else if (key === 'value-filter' || key === 'group') { if (settingsEditable.value) { toolsFieldId.value = field.fieldId; toolsKind.value = key === 'value-filter' ? 'filter' : 'group'; error.value = '' } }
      else if (key === 'up' || key === 'down') moveField(field.fieldId, key === 'up' ? -1 : 1)
      else if (String(key).startsWith('move-')) {
        const area = String(key).slice(5)
        if (area === 'row' || area === 'column' || area === 'filter' || area === 'value') {
          if (props.sidebar) void moveSidebarField(field, area)
          else editFieldDraft(field.fieldId, () => { field.area = area; if (area !== 'value') field.showDataAs = null })
        }
      }
    },
  }
}
function moveField(fieldId: string, direction: -1 | 1) {
  if (panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) return
  const fields = draft.value?.fields
  if (!fields) return
  const current = fields.findIndex(field => field.fieldId === fieldId)
  const field = fields[current]
  if (!field) return
  const areaFields = fields.filter(candidate => candidate.area === field.area)
  const sibling = areaFields[areaFields.indexOf(field) + direction]
  if (!sibling) return
  if (props.sidebar && field.area !== 'unused') { void moveSidebarField(field, field.area, areaFields.indexOf(sibling)); return }
  const target = fields.indexOf(sibling)
  editFieldDraft(fieldId, () => { fields[current] = sibling; fields[target] = field })
}
async function applyFieldTool(change: PivotFieldToolChange) {
  const captured = owner.value, current = draft.value, id = selectedId.value, fieldId = toolsFieldId.value, currentGeneration = panelGeneration
  if (!fieldId || !captured || !current || panelNavigationDisabled.value || panelStale.value || !settingsEditable.value) return
  const request = ++fieldActionRequest, signature = JSON.stringify(current), controller = new AbortController()
  fieldCommand.value = controller
  const stillCurrent = (published = false): boolean => !disposed && props.open && currentGeneration === panelGeneration && draft.value === current
    && request === fieldActionRequest && fieldCommand.value === controller && !controller.signal.aborted
    && selectedId.value === id && toolsFieldId.value === fieldId && JSON.stringify(current) === signature
    && props.studio === captured.studio && workbook.value?.id === captured.unitId && props.sheetId === captured.sheetId && pivotChartPanelOwnerCurrent(captured, published)
  fieldDialogBusy.value = true; error.value = ''
  try {
    const target = { ...pivotChartPanelOwnerContext(captured), unitId: captured.unitId, pivotTableId: id,
      hostSheetId: captured.sheetId, signal: controller.signal, fieldId }
    const command: PivotTablePanelCommand = change.kind === 'valueFilter'
      ? { id: 'sheet.command.set-pivot-value-filter', input: { ...target, filter: change.filter } }
      : change.kind === 'numberGroup' ? { id: 'sheet.command.set-pivot-number-group', input: { ...target, settings: change.settings } }
      : change.kind === 'dateGroup' ? { id: 'sheet.command.set-pivot-date-group-type', input: { ...target, type: change.type } }
      : { id: 'sheet.command.set-pivot-manual-groups', input: { ...target, groups: change.groups } }
    const accepted = await captured.execute(command, () => stillCurrent(true))
    if (!accepted || !stillCurrent(true)) return
    const changed = captured.changed()
    owner.value = captureOwner()
    toolsFieldId.value = ''; status.value = changed ? change.kind === 'valueFilter' ? '值筛选已应用。' : '字段分组已应用。' : '设置没有变化。'
    if (changed) reportChange(id)
  } catch (reason) { if (stillCurrent(true)) error.value = reason instanceof Error ? reason.message : String(reason) }
  finally { if (!disposed && request === fieldActionRequest && fieldCommand.value === controller) { fieldDialogBusy.value = false; fieldCommand.value = undefined } }
}
function sourceFieldMenu(field: PivotPanelField) {
  const hidden = props.sidebar ? sheetPivotDimension(selectedPivot.value?.fields ?? [], field) : undefined
  const generation = panelGeneration
  return {
    items: [
      ...(sheetPivotHiddenFilter(hidden) ? [{ key: 'clear-filter', label: t('dialog.filter.clearFilter', '清除筛选') }] : []),
      { key: 'row', label: t('addToRow', '添加到行') },
      { key: 'column', label: t('addToColumn', '添加到列') },
      { key: 'value', label: t('addToValue', '添加到值') },
      { key: 'filter', label: t('addToFilter', '添加到筛选') },
    ],
    onClick: ({ key }: { key: string | number }) => {
      if (panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) return
      sourceMenuId.value = ''
      if (generation !== panelGeneration || !draft.value?.fields.includes(field)) return
      if (key === 'clear-filter' && hidden && sheetPivotHiddenFilter(hidden)) {
        void executeSidebarCommand(session => ({ id: 'sheet.command.set-pivot-filter', input: { ...sidebarTarget(session),
          tableFieldId: hidden.id, items: [], partialItems: [], isAll: true } }))
        return
      }
      if (key === 'row' || key === 'column' || key === 'value' || key === 'filter') {
        if (props.sidebar) void addSidebarSourceField(field, key)
        else editFieldDraft(field.fieldId, () => { field.area = key; if (key !== 'value') field.showDataAs = null })
      }
    },
  }
}
function startFieldDrag(fieldId: string, event: DragEvent, source = false) {
  if (panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) { event.preventDefault(); return }
  const current = draft.value, captured = owner.value
  if (!current || !captured || !captured.current() || props.sidebar && !settingsEditable.value) { event.preventDefault(); return }
  sourceMenuId.value = ''
  dragSession = { draft: current, owner: captured, generation: panelGeneration, signature: JSON.stringify(current) }
  draggedFieldId.value = fieldId
  draggedSourceField.value = source
  draggedValues.value = undefined
  if (event.dataTransfer) {
    event.dataTransfer.effectAllowed = 'move'
    event.dataTransfer.setData('text/plain', fieldId)
  }
}
function startValuesDrag(event: DragEvent): void {
  const current = draft.value, captured = owner.value
  if (!current || !captured || panelNavigationDisabled.value || panelStale.value || !settingsEditable.value || !valuesState.value.visible) { event.preventDefault(); return }
  endFieldDrag(); draggedValues.value = { draft: current, owner: captured, generation: panelGeneration, signature: JSON.stringify(current) }
  if (event.dataTransfer) { event.dataTransfer.effectAllowed = 'move'; event.dataTransfer.setData('application/x-office-pivot-values', 'values') }
}
function dropField(area: PivotPanelField['area'], event: DragEvent, beforeFieldId?: string) {
  event.preventDefault()
  event.stopPropagation()
  if (panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) return
  const valuesDrag = draggedValues.value
  if (valuesDrag) {
    draggedValues.value = undefined
    if ((area !== 'row' && area !== 'column') || valuesDrag.draft !== draft.value || valuesDrag.owner !== owner.value
      || valuesDrag.generation !== panelGeneration || valuesDrag.signature !== JSON.stringify(draft.value) || !pivotChartPanelOwnerCurrent(valuesDrag.owner)) return
    const siblings = draft.value!.fields.filter(field => field.area === area), before = siblings.findIndex(field => field.fieldId === beforeFieldId)
    setValuesPosition(area, before < 0 ? siblings.length : before); return
  }
  const drag = dragSession, fieldId = draggedFieldId.value, fromSource = draggedSourceField.value
  endFieldDrag()
  if (!drag || !fieldId || drag.owner !== owner.value || drag.draft !== draft.value || drag.generation !== panelGeneration
    || drag.signature !== JSON.stringify(drag.draft) || !drag.owner.current()) return
  const fields = draft.value?.fields
  const currentIndex = fields?.findIndex(candidate => candidate.fieldId === fieldId) ?? -1
  if (!fields || currentIndex < 0) return
  if (beforeFieldId === fieldId && !(props.sidebar && fromSource && area === 'value')) return
  if (props.sidebar) {
    const field = fields[currentIndex]!
    if (area === 'unused') { if (!fromSource) void removeSidebarFields([fieldId]); return }
    const siblings = fields.filter(item => item.area === area && (fromSource || item.fieldId !== fieldId)), before = siblings.findIndex(item => item.fieldId === beforeFieldId)
    if (fromSource) void addSidebarSourceField(field, area, before < 0 ? siblings.length : before)
    else void moveSidebarField(field, area, before < 0 ? siblings.length : before)
    return
  }
  editFieldDraft(fieldId, () => {
    const [field] = fields.splice(currentIndex, 1)
    if (!field) return
    field.area = area
    if (area !== 'value') field.showDataAs = null
    const beforeIndex = beforeFieldId ? fields.findIndex(candidate => candidate.fieldId === beforeFieldId && candidate.area === area) : -1
    if (beforeIndex < 0) fields.push(field)
    else fields.splice(beforeIndex, 0, field)
  })
  draggedFieldId.value = ''
}
function openFieldFilter(fieldId: string) {
  if (panelNavigationDisabled.value || panelStale.value || settingsFieldId.value) return
  error.value = ''; void filters.open(fieldId)
}
function openFieldSettings(fieldId: string, mode: 'all' | 'showDataAs' = 'all') {
  if (panelNavigationDisabled.value || panelStale.value || !settingsEditable.value || !draft.value || !owner.value) return
  const field = draft.value?.fields.find(candidate => candidate.fieldId === fieldId)
  const modelField = selectedPivot.value?.fields.find(candidate => candidate.id === fieldId)
  if (!field || field.area !== 'value') return
  error.value = ''
  settingsFieldId.value = fieldId
  settingsMode.value = mode; settingsGeneration++
  settingsSession.value = { draft: draft.value, owner: owner.value, pivotId: selectedId.value, fieldId, signature: settingsSignature(draft.value), generation: settingsGeneration }
  fieldDisplayName.value = field.displayName ?? modelField?.displayName ?? field.fieldName
  fieldAggregation.value = field.aggregation
  fieldFormat.value = field.format ?? modelField?.format ?? ''
  fieldShowDataAs.value = createPivotShowDataAsDraft(Object.hasOwn(field, 'showDataAs') ? field.showDataAs : modelField?.showDataAs)
  fieldShowAsValid.value = true
}
async function readSettingsBaseItems(fieldId: string): Promise<PivotShowDataAsBaseItemOption[]> {
  const captured = settingsSession.value, report = settingsReport.value
  if (!captured || !report || !settingsReadable.value || !settingsCurrent(captured)) throw new Error('基准成员读取已过期，请重新读取透视表。')
  let items: PivotShowDataAsBaseItemOption[]
  if (directFieldSetting.value && captured.pivotId) {
    items = await captured.owner.getShowDataAsBaseItemOptions(captured.pivotId, fieldId)
  } else items = getPivotShowDataAsBaseItemOptions(workbook.value!, report, fieldId)
  if (!settingsReadable.value || !settingsCurrent(captured)) throw new Error('透视表基准成员读取已过期。')
  return items
}
async function applyFieldSettings() {
  const captured = settingsSession.value, report = settingsReport.value
  if (!captured || !report || settingsDisabled.value || !fieldShowAsValid.value || !settingsCurrent(captured)) return
  const request = ++settingsRequest, mode = settingsMode.value, direct = directFieldSetting.value, controller = new AbortController()
  settingsCommand.value = controller
  const stillCurrent = (published = false) => request === settingsRequest && settingsCommand.value === controller
    && !controller.signal.aborted && settingsCurrent(captured, published)
  const displayName = fieldDisplayName.value.trim(), aggregation = fieldAggregation.value, format = fieldFormat.value
  const input = fieldShowDataAs.value ? { ...fieldShowDataAs.value } : null
  settingsBusy.value = true
  error.value = ''
  try {
    if (mode === 'all' && !displayName) throw new Error('字段名称不能为空。')
    const items = input?.baseItem ? await readSettingsBaseItems(input.baseFieldId) : undefined
    const showDataAs = preparePivotShowDataAsDraft(report, input, items)
    if (!stillCurrent()) throw new Error('值字段设置已过期，草稿已保留。')
    const field = captured.draft.fields.find(candidate => candidate.fieldId === captured.fieldId)
    if (!field) throw new Error('所选字段已被移除。')
    let changed = false
    if (direct) {
      const target = { ...pivotChartPanelOwnerContext(captured.owner), unitId: captured.owner.unitId,
        pivotTableId: captured.pivotId, fieldId: field.fieldId, hostSheetId: captured.owner.sheetId, signal: controller.signal }
      const command: PivotTablePanelCommand = mode === 'showDataAs'
        ? { id: 'sheet.command.set-pivot-show-data-as', input: { ...target, showDataAs } }
        : { id: 'sheet.command.set-pivot-field-setting', input: { ...target, setting: { displayName, subtotalType: aggregation, format, showDataAs } } }
      const accepted = await captured.owner.execute(command, () => stillCurrent(true))
      if (!accepted || !stillCurrent(true)) return
      changed = captured.owner.changed()
      owner.value = captureOwner()
    }
    if (mode === 'all') { field.aggregation = aggregation; field.displayName = displayName; field.format = format }
    field.showDataAs = showDataAs
    settingsBusy.value = false; settingsCommand.value = undefined; closeSettings()
    status.value = direct ? changed ? mode === 'showDataAs' ? '值显示方式已应用。' : '值字段设置已应用。' : '设置没有变化。'
      : '值字段设置已保存到当前配置，请应用字段配置。'
    if (direct && changed) reportChange(captured.pivotId)
  } catch (reason) { if (stillCurrent(true)) error.value = reason instanceof Error ? reason.message : String(reason) }
  finally { if (!disposed && request === settingsRequest && settingsCommand.value === controller) { settingsBusy.value = false; settingsCommand.value = undefined } }
}
function reportChange(pivotId: string, created = false) {
  const pivot = workbook.value?.pivotTables?.find(candidate => candidate.id === pivotId)
  if (!pivot) return
  const payload = { pivotId, sheetId: pivot.anchor.subUnitId, outputRange: pivot.outputRange }
  if (created) emit('created', payload)
  else emit('updated', payload)
}
function cancelPanelCommand(): void {
  const pending = panelCommand.value
  panelCommand.value = undefined; busy.value = false
  pending?.controller.abort()
}
function cancelFieldCommands(): void {
  settingsCommand.value?.abort(); fieldCommand.value?.abort()
  settingsCommand.value = undefined; fieldCommand.value = undefined
  settingsRequest++; fieldActionRequest++; settingsBusy.value = false; fieldDialogBusy.value = false
}
function beginPanelCommand(): PanelCommandSession | undefined {
  const current = draft.value, captured = owner.value
  if (!current || !captured || panelNavigationDisabled.value || settingsFieldId.value || panelStale.value) return
  const session = { draft: current, owner: captured, pivotId: selectedId.value, signature: JSON.stringify(current),
    generation: panelGeneration, controller: new AbortController() }
  panelCommand.value = session; error.value = ''; status.value = ''; busy.value = true
  return session
}
function panelCommandCurrent(session: PanelCommandSession, published = false): boolean {
  return !disposed && props.open && panelCommand.value === session && !session.controller.signal.aborted
    && session.generation === panelGeneration && draft.value === session.draft && owner.value === session.owner
    && selectedId.value === session.pivotId && props.studio === session.owner.studio && workbook.value?.id === session.owner.unitId
    && props.sheetId === session.owner.sheetId && JSON.stringify(session.draft) === session.signature
    && pivotChartPanelOwnerCurrent(session.owner, published)
}
function panelCommandContext(session: PanelCommandSession) {
  return { ...pivotChartPanelOwnerContext(session.owner), hostSheetId: session.owner.sheetId, signal: session.controller.signal }
}
function finishPanelCommand(session: PanelCommandSession): void {
  if (panelCommand.value !== session) return
  panelCommand.value = undefined; busy.value = false
}
function panelCommandError(session: PanelCommandSession, reason: unknown): void {
  if (panelCommandCurrent(session, true)) error.value = reason instanceof Error ? reason.message : String(reason)
}
async function executeSidebarCommand(build: (session: PanelCommandSession) => PivotTablePanelCommand): Promise<boolean> {
  if (!props.sidebar || !selectedId.value || !settingsEditable.value) return false
  const session = beginPanelCommand()
  if (!session) return false
  try {
    const command = build(session), studio = session.owner.studio
    if (studio?.getCommandDisabledReasons(command.id, session.owner.unitId).length) throw new Error('当前命令已被锁定。')
    const accepted = await session.owner.execute(command, () => panelCommandCurrent(session, true))
    if (!accepted || !panelCommandCurrent(session, true)) {
      if (panelCommandCurrent(session, true)) { loadDraft(session.pivotId); error.value = '设置未能应用，请检查权限后重试。' }
      return false
    }
    const changed = session.owner.changed()
    loadDraft(session.pivotId)
    if (changed) reportChange(session.pivotId)
    return true
  } catch (reason) {
    if (panelCommandCurrent(session, true)) {
      const message = reason instanceof Error ? reason.message : String(reason)
      loadDraft(session.pivotId); error.value = message
    }
    return false
  } finally { finishPanelCommand(session) }
}
const sidebarTarget = (session: PanelCommandSession) => ({ ...panelCommandContext(session), unitId: session.owner.unitId, pivotTableId: session.pivotId })
function sourceChecked(fieldId: string): boolean {
  return !!draft.value && (props.sidebar ? sheetPivotTablePanelSourceChecked(draft.value, fieldId)
    : draft.value.fields.some(field => field.fieldId === fieldId && field.area !== 'unused'))
}
function removeSidebarFields(fieldIds: string[]) {
  if (!fieldIds.length) return Promise.resolve(false)
  return executeSidebarCommand(session => ({ id: 'sheet.command.remove-pivot-field', input: { ...sidebarTarget(session), fieldIds } }))
}
function addSidebarSourceField(field: PivotPanelField, area: PivotFieldArea, index?: number) {
  return executeSidebarCommand(session => {
    const report = session.owner.getWorkbook().pivotTables?.find(item => item.id === session.pivotId),
      existing = sheetPivotDimension(report?.fields ?? [], field),
      position = index ?? report?.fields.filter(item => item.area === area && (area === 'value' || item.id !== existing?.id)).length ?? 0
    if (!report) throw new Error('数据透视表已被删除。')
    return { id: 'sheet.command.set-pivot-field', input: { ...sidebarTarget(session), fieldId: field.sourceFieldId ?? field.sourceColumn - report.source.range.startCol,
      area, index: position, ...(area === 'value' || !existing ? { separateInstance: true } : { instanceId: existing.id }) } }
  })
}
function moveSidebarField(field: PivotPanelField, area: PivotFieldArea, index?: number) {
  return executeSidebarCommand(session => ({ id: 'sheet.command.set-pivot-field', input: { ...sidebarTarget(session),
    fieldId: field.sourceFieldId ?? field.fieldId, instanceId: field.fieldId, area,
    index: index ?? session.owner.getWorkbook().pivotTables?.find(item => item.id === session.pivotId)?.fields.filter(item => item.area === area && item.id !== field.fieldId).length ?? 0 } }))
}
function setSidebarOptions(options: Partial<PivotTableOptions>) {
  return executeSidebarCommand(session => ({ id: 'sheet.command.set-pivot-options', input: { ...sidebarTarget(session), options } }))
}
async function updateSource(): Promise<void> {
  if (!props.sidebar || !selectedPivot.value || !workbook.value || panelNavigationDisabled.value || !settingsEditable.value) return
  try {
    if (sourceReference.value.trim() === sheetPivotTablePanelSourceReference(workbook.value, selectedPivot.value)) return
    const reference = sourceReference.value
    await executeSidebarCommand(session => {
      const model = session.owner.getWorkbook(), report = model.pivotTables!.find(item => item.id === session.pivotId)!
      return { id: 'sheet.command.update-pivot-source', input: { ...sidebarTarget(session), source: prepareSheetPivotTablePanelSource(model, report, reference, session.owner.userId) } }
    })
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
async function pickSourceRange(): Promise<void> {
  const captured = owner.value, current = draft.value, generation = panelGeneration
  if (!captured || !current || !props.pickSource || panelNavigationDisabled.value || !settingsEditable.value || panelStale.value) return
  sourcePickBusy.value = true
  try {
    const reference = await props.pickSource(sourceReference.value)
    if (!disposed && props.open && panelGeneration === generation && owner.value === captured && draft.value === current
      && captured.current() && reference !== undefined) {
      sourceReference.value = reference; sourcePickBusy.value = false; await updateSource()
    }
  } catch (reason) {
    if (!disposed && panelGeneration === generation && captured.current()) error.value = reason instanceof Error ? reason.message : String(reason)
  } finally { if (!disposed && panelGeneration === generation) sourcePickBusy.value = false }
}
function requestDateGrouping(mode: PivotDateGroupingMode): void {
  const captured = owner.value, current = draft.value, report = selectedPivot.value
  if (!captured || !current || !report || panelNavigationDisabled.value || !settingsEditable.value || (report.dateGroupingMode ?? 'derived') === mode) return
  if (report.fields.some(field => field.dateGroupType !== undefined)) {
    dateGroupingRequest.value = { mode, owner: captured, draft: current, signature: JSON.stringify(report) }
  } else void executeSidebarCommand(session => ({ id: 'sheet.command.set-pivot-date-grouping-mode', input: { ...sidebarTarget(session), mode } }))
}
function confirmDateGrouping(): void {
  const request = dateGroupingRequest.value
  if (!request || composing.value || !request.owner.current() || owner.value !== request.owner || draft.value !== request.draft
    || JSON.stringify(selectedPivot.value) !== request.signature) { dateGroupingRequest.value = undefined; return }
  dateGroupingRequest.value = undefined
  void executeSidebarCommand(session => ({ id: 'sheet.command.set-pivot-date-grouping-mode', input: { ...sidebarTarget(session), mode: request.mode } }))
}
async function applyConfiguration() {
  const session = beginPanelCommand()
  if (!session) return
  const current = session.draft, captured = session.owner
  try {
    const model = captured.getWorkbook()
    if (fieldsStale.value) throw new Error('数据区域已改变，请重新读取字段后配置。')
    const created = !current.pivotId, id = current.pivotId || `pivot-${crypto.randomUUID()}`
    const input = { ...preparePivotPanelInput(model, current, id), ...panelCommandContext(session) }
    const accepted = await captured.execute({ id: CONFIGURE_PIVOT_COMMAND, input }, () => panelCommandCurrent(session, true))
    if (!accepted || !panelCommandCurrent(session, true)) {
      if (props.sidebar && panelCommandCurrent(session, true)) { loadDraft(session.pivotId); error.value = '字段配置未能应用，请检查权限后重试。' }
      return
    }
    const changed = captured.changed()
    loadDraft(id)
    status.value = changed ? created ? '数据透视表已创建，可在画布中查看结果。' : '字段配置已应用。' : '设置没有变化。'
    if (changed) reportChange(id, created)
  } catch (reason) {
    if (props.sidebar && panelCommandCurrent(session, true)) {
      const message = reason instanceof Error ? reason.message : String(reason)
      loadDraft(session.pivotId); error.value = message
    } else panelCommandError(session, reason)
  }
  finally { finishPanelCommand(session) }
}
async function refreshPivot() {
  if (!selectedId.value) return
  const session = beginPanelCommand()
  if (!session) return
  try {
    const input = { ...panelCommandContext(session), unitId: session.owner.unitId, pivotTableId: session.pivotId }
    const accepted = await session.owner.execute({ id: 'sheet.command.refresh-pivot-table', input }, () => panelCommandCurrent(session, true))
    if (!accepted || !panelCommandCurrent(session, true)) return
    const changed = session.owner.changed()
    loadDraft(session.pivotId); status.value = '已根据当前数据源刷新结果。'
    if (changed) reportChange(session.pivotId)
  } catch (reason) { panelCommandError(session, reason) }
  finally { finishPanelCommand(session) }
}
async function insertPivotChart() {
  if (!selectedId.value) return
  const session = beginPanelCommand()
  if (!session) return
  try {
    const pivot = session.owner.getWorkbook().pivotTables?.find(candidate => candidate.id === session.pivotId)
    if (!pivot) throw new Error('所选数据透视表已被删除。')
    const command: PivotTablePanelCommand = { id: PIVOT_CHART_COMMANDS.insert, input: { ...panelCommandContext(session), unitId: session.owner.unitId,
      sheetId: session.owner.sheetId, pivotChartId: `pivot-chart-${crypto.randomUUID()}`, chart: { type: 'bar',
        source: { kind: 'pivotTable', pivotTableRef: { unitId: session.owner.unitId, subUnitId: pivot.anchor.subUnitId, pivotTableId: pivot.id } },
        positionCell: 'F2', position: { x: 0, y: 0 }, size: { width: 480, height: 300 } } } }
    const accepted = await session.owner.execute(command, () => panelCommandCurrent(session, true))
    if (!accepted || !panelCommandCurrent(session, true)) return
    loadDraft(session.pivotId)
    status.value = '透视图已创建，并与此数据透视表关联。'
    reportChange(session.pivotId)
  } catch (reason) { panelCommandError(session, reason) }
  finally { finishPanelCommand(session) }
}
async function removePivot() {
  if (!selectedId.value) return
  const session = beginPanelCommand()
  if (!session) return
  try {
    const input = { ...panelCommandContext(session), unitId: session.owner.unitId, pivotTableId: session.pivotId }
    const accepted = await session.owner.execute({ id: 'sheet.command.remove-pivot-table', input }, () => panelCommandCurrent(session, true))
    if (!accepted || !panelCommandCurrent(session, true)) return
    loadDraft(); status.value = '数据透视表已删除，可撤销恢复。'
  } catch (reason) { panelCommandError(session, reason) }
  finally { finishPanelCommand(session) }
}
async function navigateHistory(direction: 'undo' | 'redo') {
  if (panelNavigationDisabled.value || settingsFieldId.value) return
  try {
    const captured = owner.value, id = selectedId.value
    if (!captured) throw new Error('透视表历史宿主已关闭。')
    await captured.navigateHistory(direction)
    if (disposed || !hostContext.active() || props.studio !== captured.studio || props.sheetId !== captured.sheetId) return
    loadDraft(workbook.value?.pivotTables?.some(pivot => pivot.id === id) ? id : '')
    status.value = direction === 'undo' ? '已撤销上一步工作簿操作。' : '已重做工作簿操作。'
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function onPivotSelect(value: string | number) { if (!panelNavigationDisabled.value && !settingsFieldId.value) loadDraft(String(value)) }
function close() { if (!panelCloseDisabled.value) { cancelPanelCommand(); cancelFieldCommands(); filters.close(false); closeSettings(); owner.value?.revoke(); emit('update:open', false) } }
function startComposition(): void { cancelPanelCommand(); cancelFieldCommands(); compositionGeneration++; composing.value = true }
function endComposition(): void {
  const ended = compositionGeneration
  void nextTick(() => {
    if (disposed || ended !== compositionGeneration) return
    composing.value = false
    drainPendingLoad()
    if (!props.open) { closeSettings(); owner.value = undefined }
  })
}
function drainPendingLoad(): void {
  if (disposed || composing.value || filterComposing.value || pendingLoad === undefined) return
  const id = pendingLoad; pendingLoad = undefined
  if (props.open) loadDraft(id)
  else { closeSettings(); owner.value = undefined }
}
watch(filterComposing, value => { if (!value) drainPendingLoad() })
watch([() => props.studio?.currentUserId, () => props.studio?.workbenchNavigationGeneration,
  () => props.studio?.activeWorkbookId, () => props.studio?.editor.state.activeKind, () => workbook.value?.activeSheetId,
  () => props.studio && workbook.value?.id ? props.studio.editor.history.captureSavepoint(workbook.value.id).generation : -1,
  () => props.standalone?.read().view, () => props.standalone?.read().revision, () => props.standalone?.read().navigationKey,
  () => props.standalone?.read().userId, () => props.standalone?.read().region], () => {
  modelRevision.value++
  if (panelCommand.value && !panelCommandCurrent(panelCommand.value, true)) cancelPanelCommand()
  if (owner.value && !owner.value.current(true)) cancelFieldCommands()
}, { flush: 'sync' })
watch([() => props.studio, () => props.workbookId], ([studio], _previous, onCleanup) => {
  if (!studio) return
  const changed = (id: string): void => { if (!disposed && id === workbook.value?.id) modelRevision.value++ }
  const listeners = [
    studio.events.addEvent('CommandExecuted', event => { if (event.unitId) changed(event.unitId) }),
    studio.events.addEvent('Undo', event => { if (event.kind === 'workbook') changed(event.unitId) }),
    studio.events.addEvent('Redo', event => { if (event.kind === 'workbook') changed(event.unitId) }),
    studio.events.addEvent('PivotTableChanged', event => changed(event.unitId)),
    studio.events.addEvent('SheetValueChanged', event => changed(event.workbookId)),
    studio.events.addEvent('SheetStructureChanged', event => changed(event.workbookId)),
    studio.events.addEvent('WorkbookDisposed', event => {
      if (event.workbookId === owner.value?.unitId) { cancelPanelCommand(); cancelFieldCommands(); modelRevision.value++; settingsGeneration++; settingsRequest++; fieldActionRequest++; settingsSession.value = undefined; owner.value?.revoke(); owner.value = undefined; emit('update:open', false) }
    }),
  ]
  onCleanup(() => listeners.forEach(listener => listener.dispose()))
}, { immediate: true })
onScopeDispose(() => { cancelPanelCommand(); cancelFieldCommands(); owner.value?.revoke(); disposed = true; panelGeneration++; settingsGeneration++; settingsRequest++; fieldActionRequest++; settingsSession.value = undefined })
watch(() => busy.value || sourcePickBusy.value || !!dateGroupingRequest.value || settingsDialogBusy.value || composing.value || filterComposing.value || filterOpen.value || Boolean(settingsFieldId.value || toolsFieldId.value || numberFormatOpen.value),
  value => emit('busy-change', value), { immediate: true, flush: 'sync' })
</script>

<template>
  <component :is="sidebar ? 'aside' : Modal" v-bind="surfaceProps" @cancel="close">
    <header v-if="sidebar" class="pivot-sidebar-header">
      <span>{{ t('title', '数据透视表') }}</span><Button type="text" size="small" :aria-label="translate('common.close', '关闭')" :disabled="panelCloseDisabled" @click="close"><X :size="16" /></Button>
    </header>
    <Segmented v-if="sidebar" v-model:value="sidebarMode" class="pivot-sidebar-modes" :options="sidebarModes" block :disabled="panelNavigationDisabled || !!settingsFieldId" />
    <div ref="panelElement" class="pivot-panel" :style="panelStyle" data-testid="pivot-table-panel">
      <Alert v-if="panelStale" type="warning" title="内容、用户或历史已更改。当前草稿已保留，请重新读取后再应用。" show-icon>
        <template #action><Button size="small" :disabled="panelNavigationDisabled" @click="loadDraft(selectedId)">重新读取</Button></template>
      </Alert>
      <Form layout="vertical" class="pivot-form" :disabled="busy || sourcePickBusy || !!dateGroupingRequest || settingsDialogBusy || !!settingsFieldId || !!toolsFieldId || filterOpen || panelStale && !composing || sidebar && !settingsEditable" @submit.prevent
        @compositionstart.capture="startComposition" @compositionend.capture="endComposition">
      <div v-if="!sidebar" class="pivot-panel-selector"><FormItem label="选择数据透视表" :html-for="`${fieldId}-report`"><Select :id="`${fieldId}-report`" :value="selectedId" :options="pivotOptions" aria-label="选择数据透视表" @change="onPivotSelect" /></FormItem></div>
      <template v-if="draft">
        <FormItem v-if="sidebar && sidebarMode === 'fields'" :label="t('sourceRangeLabel', '数据源')" :html-for="`${fieldId}-sidebar-source`">
          <div class="pivot-source-reference"><Input :id="`${fieldId}-sidebar-source`" v-model:value="sourceReference" :aria-label="t('sourceRangeLabel', '数据源')" size="small" @press-enter="updateSource" @blur="updateSource" />
            <Button v-if="pickSource" size="small" :aria-label="translate('sheet.pivot-table.pick-range', '选择范围')" :loading="sourcePickBusy" :disabled="panelNavigationDisabled || !settingsEditable" @mousedown.prevent @click="pickSourceRange"><Grid2X2 :size="14" /></Button>
          </div>
        </FormItem>
        <section v-if="!sidebar" class="pivot-locations" aria-label="数据透视表数据源和位置">
          <FormItem label="透视表数据源工作表" :html-for="`${fieldId}-source-sheet`"><Select :id="`${fieldId}-source-sheet`" v-model:value="draft.sourceSheetId" :options="sheetOptions" aria-label="透视表数据源工作表" :disabled="panelNavigationDisabled || !!settingsFieldId || panelStale" /></FormItem>
          <FormItem label="数据区域"><Input v-model:value="draft.sourceRange" aria-label="透视表数据区域" placeholder="例如 A1:C20" /></FormItem>
          <FormItem label="透视表放置工作表" :html-for="`${fieldId}-target-sheet`"><Select :id="`${fieldId}-target-sheet`" v-model:value="draft.targetSheetId" :options="sheetOptions" aria-label="透视表放置工作表" :disabled="panelNavigationDisabled || !!settingsFieldId || panelStale" /></FormItem>
          <FormItem label="起始单元格"><Input v-model:value="draft.targetAddress" aria-label="透视表起始单元格" placeholder="例如 E1" /></FormItem>
        </section>
        <div v-if="!sidebar" class="pivot-fields-header"><span>字段</span><Button size="small" @click="loadFields">读取字段</Button></div>
        <p v-if="fieldsStale" class="pivot-hint">数据区域已改变，请读取字段后重新配置。</p>
        <section v-if="!sidebar || sidebarMode === 'fields'" class="pivot-area-layout" :aria-label="t('fieldPanel', '字段配置')">
          <div class="pivot-source-area" aria-label="未放置字段">
            <span class="pivot-area-title">{{ t('sourceFieldTile', '数据源字段') }}</span>
            <p class="pivot-source-description">{{ t('sourceFieldDescription', '选择字段并将其添加到透视表区域') }}</p>
            <FormItem class="pivot-search-item"><Input v-model:value="fieldSearch" :aria-label="t('searchFieldPlaceholder', '查找字段')" :placeholder="t('searchFieldPlaceholder', '查找字段')" allow-clear><template #prefix><Search :size="16" /></template></Input></FormItem>
            <div class="pivot-field-list" data-testid="pivot-source-field-viewport" @dragover.prevent @drop="dropField('unused', $event)">
              <div v-for="field in visibleFields" :key="field.fieldId" class="pivot-source-field" :class="{ 'is-dragging': draggedFieldId === field.fieldId }" :data-field-id="field.fieldId" :draggable="!panelNavigationDisabled && (!sidebar || settingsEditable)" @dragstart="startFieldDrag(field.fieldId, $event, true)" @dragend="endFieldDrag" @contextmenu.prevent.stop="sourceMenuOpen(field.fieldId, true)">
                <GripVertical :size="16" class="pivot-field-grip" aria-hidden="true" />
                <Checkbox :checked="sourceChecked(field.fieldId)" :aria-label="`添加字段 ${field.fieldName}`" @change="toggleField(field.fieldId, !sourceChecked(field.fieldId))" />
                <span class="pivot-field-name" :title="field.fieldName">{{ field.fieldName }}</span>
                  <Dropdown :trigger="['click']" placement="bottomRight" :open="sourceMenuId === field.fieldId" @open-change="open => sourceMenuOpen(field.fieldId, open)" :menu="sourceFieldMenu(field)" :classes="{ root: 'office-command-menu' }"><Button type="text" size="small" :aria-label="`字段 ${field.fieldName} 添加到区域`"><ChevronDown :size="16" /></Button></Dropdown>
              </div>
              <p v-if="!visibleFields.length" class="pivot-empty">{{ t('noMatchingFields', '没有匹配的字段') }}</p>
            </div>
          </div>
          <div class="pivot-area-grid" data-testid="pivot-field-areas">
            <section v-for="area in fieldAreas" :key="area.area" class="pivot-area" :aria-label="`${area.label}区域`" @dragover.prevent @drop="dropField(area.area, $event)">
              <h3 class="pivot-area-title">{{ t(area.area, area.label) }}</h3>
              <div class="pivot-field-list">
              <template v-for="item in area.entries" :key="item.kind === 'field' ? item.field.fieldId : 'synthetic-values'">
                <PivotValuesFieldCard v-if="item.kind === 'values'" :state="item.values" subject-label="透视表"
                  :disabled="panelNavigationDisabled || panelStale || !settingsEditable" @change="setValuesPosition" @drag-start="startValuesDrag"
                  @drag-end="draggedValues = undefined" @dragover.prevent @drop="dropField(area.area, $event, area.fields[valuesState.effectiveIndex]?.fieldId)" />
                <div v-else class="pivot-field" :class="{ 'is-dragging': draggedFieldId === item.field.fieldId }" :data-field-id="item.field.fieldId" draggable="true"
                  @dragover.prevent @drop="dropField(area.area, $event, item.field.fieldId)" @dragstart="startFieldDrag(item.field.fieldId, $event)" @dragend="endFieldDrag">
                <GripVertical class="pivot-field-grip" :size="16" aria-hidden="true" /><span class="pivot-field-name" :title="item.field.displayName ?? item.field.fieldName">{{ item.field.displayName ?? item.field.fieldName }}</span>
                  <Dropdown :trigger="['click']" placement="bottomRight" :menu="fieldMenu(item.field)" :classes="{ root: 'office-command-menu' }"><Button type="text" size="small" :aria-label="`字段 ${item.field.fieldName} 操作`"><Ellipsis :size="16" /></Button></Dropdown>
                </div>
              </template>
                <p v-if="!area.entries.length" class="pivot-empty">{{ t(`${area.area}Desc`, '拖动字段到此处') }}</p>
              </div>
            </section>
          </div>
        </section>
        <PivotTableConfigFields v-if="sidebar && sidebarMode === 'config'" :options="draft.options" :date-grouping-mode="selectedPivot?.dateGroupingMode ?? 'derived'"
          :disabled="panelNavigationDisabled || panelStale || !settingsEditable" @change="setSidebarOptions" @date-grouping="requestDateGrouping" />
        <section v-if="!sidebar" class="pivot-options" aria-label="透视表汇总选项">
          <FormItem label="透视表报表布局" :html-for="`${fieldId}-layout`"><Select :id="`${fieldId}-layout`" :value="draft.options.layout ?? 'tabular'" :options="[{ label: '紧凑形式', value: 'compact' }, { label: '大纲形式', value: 'outline' }, { label: '表格形式', value: 'tabular' }]"
            aria-label="透视表报表布局" :disabled="panelNavigationDisabled || panelStale || !settingsEditable"
            @change="value => { if (draft && (value === 'compact' || value === 'outline' || value === 'tabular')) draft.options.layout = value }" /></FormItem>
          <FormItem class="pivot-option-item"><Switch v-model:checked="draft.options.showRowGrandTotal" size="small" aria-label="显示行总计" />行总计</FormItem>
          <FormItem class="pivot-option-item"><Switch v-model:checked="draft.options.showColGrandTotal" size="small" aria-label="显示列总计" />列总计</FormItem>
          <FormItem class="pivot-option-item"><Switch v-model:checked="draft.options.showRowSubtotals" size="small" aria-label="显示行小计" />行小计</FormItem>
          <FormItem class="pivot-option-item"><Switch v-model:checked="draft.options.showColSubtotals" size="small" aria-label="显示列小计" />列小计</FormItem>
          <FormItem class="pivot-option-item"><Switch v-model:checked="draft.options.repeatRowLabels" size="small" aria-label="重复行标签" />重复行标签</FormItem>
          <FormItem class="pivot-option-item"><Switch :checked="draft.options.allowMultipleFilters === true" size="small" aria-label="允许字段使用多个筛选"
            :disabled="panelNavigationDisabled || panelStale || !settingsEditable" @update:checked="setAllowMultipleFilters" />允许多个筛选</FormItem>
          <PivotValuesPositionFields :state="valuesState" subject-label="透视表" :disabled="panelNavigationDisabled || panelStale || !settingsEditable" @change="setValuesPosition" />
        </section>
        <p v-if="selectedPivot?.outputRange" class="pivot-hint" data-testid="pivot-output-range">结果区域：{{ workbook?.sheets.find(sheet => sheet.id === selectedPivot?.anchor.subUnitId)?.name }}!{{ pivotRangeAddress(selectedPivot.outputRange) }}</p>
      </template>
      <p v-if="error" class="pivot-error" role="alert">{{ error }}</p>
      <p v-if="status" class="pivot-status" role="status">{{ status }}</p>
      <div v-if="!sidebar" class="pivot-actions">
        <Button size="small" :disabled="busy || !history?.canUndo" @click="navigateHistory('undo')">撤销透视操作</Button>
        <Button size="small" :disabled="busy || !history?.canRedo" @click="navigateHistory('redo')">重做透视操作</Button>
        <Button v-if="selectedId" size="small" :loading="busy" @click="refreshPivot">刷新数据</Button>
        <Button v-if="selectedId && selectedPivot?.outputRange" size="small" :disabled="busy" @click="insertPivotChart">插入关联透视图</Button>
        <Button v-if="selectedId" size="small" danger :disabled="busy" @click="removePivot">删除数据透视表</Button>
        <span class="pivot-actions-spacer" />
        <Button :disabled="panelCloseDisabled" @click="close">关闭</Button>
        <Button v-if="draft" type="primary" :loading="busy" :aria-label="draft.pivotId ? '应用字段配置' : '创建数据透视表'" @click="applyConfiguration">{{ draft.pivotId ? '应用字段配置' : '创建数据透视表' }}</Button>
      </div>
      </Form>
      <div v-if="sidebar" class="pivot-sidebar-settings"><Button type="text" size="small" :disabled="panelNavigationDisabled || !!settingsFieldId || panelStale" @click="emit('settings', selectedId)">{{ translate('sheet.pivot-table.settings', '透视表设置') }}</Button></div>
    </div>
  </component>
  <Modal :open="Boolean(dateGroupingRequest)" :title="t('config.dateGroupingSwitchTitle', '更改日期分组模式？')" :width="400"
    :keyboard="!composing" :mask="{ closable: false }" :closable="!composing" :root-style="panelStyle"
    :ok-text="t('dialog.ok', '确定')" :cancel-text="t('dialog.cancel', '取消')" @ok="confirmDateGrouping" @cancel="dateGroupingRequest = undefined">
    <p>{{ t('config.dateGroupingSwitchMessage', '更改模式将移除现有日期分组。') }}</p>
  </Modal>
  <Modal :open="filterOpen" :title="null" :width="360" :footer="null" :root-style="panelStyle" :closable="false" :mask="false"
    :keyboard="false" :focusable="{ trap: true, focusTriggerAfterClose: false }" destroy-on-hidden @cancel="filters.close()">
    <PivotChartFieldFilterPopup v-if="filterButton" :key="filterFieldId" :field="filterButton" :draft="filterDraft" :conditions="filterConditions"
      subject-label="透视表" test-id="pivot-table-field-filter-popup" :show-sort="filterButton.area === 'row' || filterButton.area === 'column'"
      :show-management="false" :readable="filterReadable" :loading="filterLoading" :busy="filterBusy" :composing="filterComposing"
      :disabled="filterEditDisabled" :navigation-disabled="filterNavigationDisabled" :stale="filterStale" :error="filterError"
      @search="filters.search" @select="filters.select" @select-all="filters.selectAll" @date-change="filters.dateChange" @label-change="filters.labelChange"
      @action="filterAction" @retry="filters.open(filterFieldId)" @close="filters.close()" @composition-start="filters.compositionStart"
      @composition-end="filters.compositionEnd" @keydown="filters.keydown" />
  </Modal>
  <Modal :open="open && Boolean(settingsFieldId)" :title="settingsMode === 'showDataAs' ? '值显示方式' : '字段设置'" :width="460" :footer="null" :root-style="panelStyle"
    :mask="{ closable: false }" :keyboard="!settingsDialogBusy && !composing && !numberFormatOpen" :closable="!settingsDialogBusy && !composing"
    :focus-trigger-after-close="false" :after-open-change="settingsOpened" destroy-on-hidden @cancel="closeSettings">
    <Form v-if="settingsField" layout="vertical" class="pivot-settings-dialog" :style="panelStyle" data-testid="pivot-field-settings" @submit.prevent="applyFieldSettings"
      @compositionstart.capture="startComposition" @compositionend.capture="endComposition">
      <template v-if="settingsMode === 'all'">
        <FormItem class="pivot-settings-name" label="字段名称"><span v-if="settingsReadable" class="pivot-settings-source">源字段：{{ settingsField.fieldName }}</span><Input v-model:value="fieldDisplayName" size="small" aria-label="值字段显示名称" :disabled="settingsDialogBusy || !composing && (panelStale || !settingsEditable)" /></FormItem>
        <FormItem label="汇总方式"><RadioGroup v-model:value="fieldAggregation" class="pivot-aggregation-list" :options="aggregationOptions" orientation="vertical" :disabled="settingsDisabled" aria-label="汇总方式" /></FormItem>
      </template>
      <PivotShowDataAsFields :value="fieldShowDataAs" :report="settingsReadable ? settingsReport : undefined" :load-base-items="readSettingsBaseItems"
        :readable="settingsReadable && !panelStale" :disabled="settingsDisabled" :context-key="`${settingsGeneration}:${owner?.revision}:${owner?.historyGeneration}:${studio?.currentUserId}`"
        @update:value="fieldShowDataAs = $event" @validity-change="fieldShowAsValid = $event" />
      <Button v-if="settingsMode === 'all'" :disabled="settingsDisabled" @click="numberFormatDraft = fieldFormat || 'General'; numberFormatOpen = true">数字格式</Button>
      <Alert v-if="settingsHostError || !settingsEditable" type="info" :title="settingsHostError || '当前用户没有修改透视表来源或输出范围的权限。'" show-icon />
      <Alert v-if="panelStale" type="warning" title="此设置草稿已过期。请取消并在主面板重新读取。" show-icon />
      <Alert v-if="error" type="error" :title="error" show-icon />
      <div class="pivot-settings-footer"><Button :disabled="settingsDialogBusy || composing" @click="closeSettings">取消</Button><Button type="primary" aria-label="确定" :loading="settingsBusy" :disabled="settingsDisabled || !fieldShowAsValid || settingsMode === 'all' && !fieldDisplayName.trim()" @click="applyFieldSettings">确定</Button></div>
    </Form>
  </Modal>
  <Modal :open="open && numberFormatOpen" title="数字格式" :width="400" :footer="null" :root-style="panelStyle" :mask="{ closable: false }" :keyboard="!composing && !settingsDialogBusy" :closable="!composing && !settingsDialogBusy" destroy-on-hidden @cancel="numberFormatOpen = false">
    <Form layout="vertical" class="pivot-settings-dialog" :style="panelStyle" @submit.prevent @compositionstart.capture="startComposition" @compositionend.capture="endComposition">
      <FormItem label="数字格式类型" :html-for="`${fieldId}-number-format`"><Select :id="`${fieldId}-number-format`" v-model:value="numberFormatDraft" :options="numberFormatOptions" aria-label="数字格式类型" :disabled="settingsDisabled" /></FormItem>
      <FormItem label="格式代码"><Input v-model:value="numberFormatDraft" aria-label="数字格式代码" :disabled="settingsDialogBusy || !composing && (panelStale || !settingsEditable)" /></FormItem>
      <output class="pivot-format-preview" aria-label="数字格式预览">{{ numberFormatPreview }}</output>
      <div class="pivot-settings-footer"><Button :disabled="composing || settingsDialogBusy" @click="numberFormatOpen = false">取消</Button><Button type="primary" :disabled="settingsDisabled" @click="fieldFormat = numberFormatDraft; numberFormatOpen = false">确定</Button></div>
    </Form>
  </Modal>
  <PivotFieldToolsDialog v-if="toolsField && workbook && selectedPivot" :open="Boolean(toolsFieldId)" :kind="toolsKind" :workbook="workbook" :pivot="selectedPivot" :field="toolsField"
    :busy="fieldDialogBusy" :error="error" :stale="panelStale" :readable="settingsReadable" :editable="settingsEditable" :supports-date-grouping="toolsDateSupported"
    @close="toolsFieldId = ''" @apply="applyFieldTool" @composition-start="startComposition" @composition-end="endComposition" />
</template>

<style scoped>
.pivot-panel { display: flex; flex-direction: column; gap: 12px; min-width: 0; }
.pivot-table-sidebar { display: flex; flex-direction: column; flex: 1; width: 100%; height: 100%; min-width: 0; overflow: hidden; }
.pivot-sidebar-header { display: flex; flex: 0 0 auto; align-items: center; justify-content: space-between; min-height: 40px; padding: 4px 12px; border-bottom: 1px solid var(--pivot-border); font-size: 14px; font-weight: 500; }
.pivot-sidebar-modes { flex: 0 0 auto; margin: 12px; }
.pivot-table-sidebar > .pivot-panel { flex: 1; min-height: 0; padding: 0 12px 16px; overflow-y: auto; }
.pivot-table-sidebar .pivot-form { gap: 16px; padding-top: 16px; flex: 1 0 auto; }
.pivot-table-sidebar .pivot-area-layout { display: flex; flex-direction: column; gap: 16px; flex: 1; }
.pivot-table-sidebar .pivot-source-area { display: flex; flex-direction: column; flex: 1; min-height: 0; padding: 0; }
.pivot-table-sidebar .pivot-source-area .pivot-field-list { flex: 1 1 0; min-height: 48px; padding: 8px 16px; gap: 0; }
.pivot-table-sidebar .pivot-area-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 16px; flex-shrink: 0; }
.pivot-table-sidebar .pivot-area { min-width: 0; min-height: 0; padding: 0; }
.pivot-table-sidebar .pivot-area-title { font-size: 14px; }
.pivot-table-sidebar .pivot-area .pivot-field-list { height: 161px; border-radius: 8px; overflow-x: hidden; }
.pivot-table-sidebar .pivot-source-field { box-sizing: border-box; height: 32px; min-height: 32px; border-radius: 6px; }
.pivot-table-sidebar .pivot-source-field:is(:hover, :focus-within, .is-dragging) { background: v-bind('token.colorFillSecondary'); }
.pivot-source-field .pivot-field-name { min-width: 0; flex: 1; }
.pivot-table-sidebar .pivot-source-field :deep(.ant-btn) { width: 20px; height: 20px; padding: 0; }
.pivot-table-sidebar .pivot-source-field:not(:hover, :focus-within) :deep(.ant-btn:not([aria-expanded=true])) { opacity: 0; }
.pivot-source-reference { display: flex; align-items: center; gap: 4px; }
.pivot-source-reference :deep(.ant-input) { min-width: 0; }
.pivot-sidebar-settings { display: flex; justify-content: flex-end; border-top: 1px solid var(--pivot-border); padding-top: 8px; }
.pivot-form { display: flex; flex-direction: column; gap: 12px; min-width: 0; }
.pivot-form :deep(.ant-form-item) { margin-bottom: 0; }
.pivot-form :deep(.ant-form-item-label) { padding-bottom: 5px; }
.pivot-search-item :deep(.ant-form-item-label) { display: none; }
.pivot-panel-selector { max-width: 100%; }
.pivot-locations { display: grid; grid-template-columns: 1fr 1fr; gap: 10px 16px; }
.pivot-fields-header { display: flex; align-items: center; justify-content: space-between; padding-top: 4px; color: var(--pivot-text); font-weight: 600; }
.pivot-area-layout { display: grid; grid-template-columns: minmax(180px, 0.8fr) minmax(0, 1.8fr); gap: 12px; min-height: 200px; }
.pivot-area-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px 16px; }
.pivot-area, .pivot-source-area { box-sizing: border-box; min-height: 200px; padding: 4px; }
.pivot-area-title { display: block; margin: 0 0 8px; color: var(--pivot-text); font-size: 13px; font-weight: 500; line-height: 20px; }
.pivot-source-description { margin: -4px 0 8px; color: var(--pivot-secondary); font-size: 12px; line-height: 16px; }
.pivot-source-area :deep(.ant-input-affix-wrapper) { margin-bottom: 8px; }
.pivot-field-list { box-sizing: border-box; display: flex; flex-direction: column; gap: 4px; height: 161px; overflow-y: auto; padding: 8px; border: 1px solid var(--pivot-border); border-radius: 6px; background: var(--pivot-surface); }
.pivot-source-field { display: flex; align-items: center; gap: 8px; min-height: 32px; padding: 2px 4px; border-radius: 4px; cursor: grab; }
.pivot-field { display: grid; grid-template-columns: 16px minmax(0, 1fr) auto; gap: 5px; align-items: center; min-height: 28px; padding: 2px 4px; border: 1px solid transparent; border-radius: 4px; background: v-bind('token.colorBgContainer'); cursor: grab; }
.pivot-field.is-dragging { opacity: 0.55; }
.pivot-field-grip { color: var(--pivot-muted); }
.pivot-field-name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 12px; color: var(--pivot-text); }
.pivot-field :deep(.ant-btn) { padding: 0; }
.pivot-empty { margin: auto; color: var(--pivot-muted); font-size: 12px; text-align: center; }
.pivot-options { display: flex; align-items: center; gap: 10px 16px; flex-wrap: wrap; padding: 4px 0; }
.pivot-options :deep(.pivot-option-item) { display: flex; flex: 0 0 auto; align-items: center; gap: 6px; margin: 0; }
.pivot-options :deep(.pivot-option-item .ant-form-item-control-input-content) { display: flex; align-items: center; gap: 6px; }
.pivot-options :deep(.ant-select) { min-width: 76px; }
.pivot-hint, .pivot-status, .pivot-error { margin: 0; font-size: 12px; line-height: 1.6; }
.pivot-hint { color: var(--pivot-secondary); }
.pivot-error { color: var(--pivot-error); background: var(--pivot-error-bg); padding: 8px 10px; border-radius: 4px; }
.pivot-status { color: var(--pivot-success); }
.pivot-actions { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; padding-top: 12px; border-top: 1px solid var(--pivot-border); }
.pivot-actions-spacer { flex: 1; }
.pivot-settings-footer { display: flex; align-items: center; gap: 8px; }
.pivot-settings-dialog { display: flex; flex-direction: column; gap: 16px; }
.pivot-settings-dialog :deep(.ant-form-item) { margin-bottom: 0; }
.pivot-settings-dialog :deep(.ant-form-item-label) { padding-bottom: 6px; }
.pivot-settings-name :deep(.ant-form-item-control-input-content) { display: flex; flex-direction: column; gap: 6px; }
.pivot-settings-source { color: var(--pivot-secondary); font-size: 12px; }
.pivot-aggregation-list { display: flex; flex-direction: column; height: 160px; overflow-y: auto; padding: 4px; border: 1px solid var(--pivot-border); border-radius: 4px; }
.pivot-aggregation-list :deep(.ant-radio-wrapper) { flex: 0 0 28px; align-items: center; margin: 0; padding: 2px 8px; }
.pivot-format-preview { padding: 12px; border: 1px solid var(--pivot-border); border-radius: 4px; text-align: right; }
.pivot-settings-footer { justify-content: flex-end; padding-top: 12px; }
@media (max-width: 620px) { .pivot-locations, .pivot-area-layout { grid-template-columns: 1fr; } .pivot-area-grid { grid-template-columns: 1fr; } .pivot-field { gap: 3px; } .pivot-actions-spacer { display: none; } }
</style>
