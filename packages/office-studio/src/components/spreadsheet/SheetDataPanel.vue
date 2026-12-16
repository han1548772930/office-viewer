<script setup lang="ts">
import { Button, Checkbox, Form, FormItem, Input, InputNumber, Modal, Radio, RadioGroup, Segmented, Select, Switch, Tree, theme, type TreeEmits } from 'antdv-next'
import { computed, onBeforeUnmount, ref, shallowRef, useId, watch } from 'vue'
import { ArrowDownAZ, ArrowLeftToLine, ArrowRightToLine, ArrowUpAZ, GripVertical, Trash2 } from 'lucide-vue-next'
import { FOffice } from '../../api/facade'
import type { OfficeStudio } from '../../api/office-studio'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import type { CellRange, SheetFilterConditionOperator, SheetFilterCriteria, SheetSortOrientation } from '../../domain/model'
import {
  CONFIGURE_SHEET_FILTER_COMMAND, dataPanelAddress, parseDataPanelRange, parseDataPanelScalar,
  dataPanelNativeSortMatches, dataPanelSortKeyBounds, parseDataPanelSourceRange, prepareDataPanelSort, prepareDataPanelSortRange,
  readDataPanelFields, readDataPanelSortDraft, readDataPanelSortFields, readDataPanelValues,
  readDataPanelColors, readDataPanelSelectedValueKeys, type DataPanelColor, type DataPanelField, type DataPanelValue, type PanelSortKey, type PanelSortRangeChoice, type PanelSortRangeSelection,
} from '../../features/sheet-sort-filter/sheet-data-panel-state'
import { prepareSmartSheetFilterRange } from '../../features/sheet-sort-filter/sheet-data-range.ts'
import { canonicalSheetFilterColor } from '../../features/sheet-sort-filter/sheet-filter-colors.ts'
import { buildSheetFilterValueTree, searchSheetFilterValueTree, sheetFilterOnlyValueKeys, sheetFilterValueTreeSelection, toggleSheetFilterValueTreeNode,
  type SheetFilterValueTreeNode } from '../../features/sheet-sort-filter/sheet-filter-value-tree.ts'
import { sheetCompoundFilterFromDrafts, sheetFilterConditionDraft } from '../../features/sheet-sort-filter/sheet-filter-condition-draft.ts'
import SheetFilterConditionFields from './SheetFilterConditionFields.vue'
import { isTableRecordFilter, selectDisplayedTableRecords, tableRecordCounts, tableRecordFilterFromDraft } from '../../features/sheet-tables/sheet-table-record-filter-draft.ts'
import { tableItemSearch, tableManualFilterFromDraft, usesManualTableItems } from '../../features/sheet-tables/sheet-table-manual-filter-draft.ts'
import { hiddenLegacyTableRecords, usesLegacyTableItems, legacyTableFilterFromDraft } from '../../features/sheet-tables/sheet-table-legacy-filter-draft.ts'
import SheetTableConditionFields from './SheetTableConditionFields.vue'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import SheetTableFilterItems from './SheetTableFilterItems.vue'
import SheetTableFilterColors from './SheetTableFilterColors.vue'
import { tableColorFilterFromDraft } from '../../features/sheet-tables/sheet-table-color-filter-draft.ts'
import { useSheetTableFilterAnchor } from './use-sheet-table-filter-anchor.ts'
import SheetTableRowFields from './SheetTableRowFields.vue'
import SheetTableConfigFields from './SheetTableConfigFields.vue'
import SheetTableConvertFields from './SheetTableConvertFields.vue'
import type { SheetTableConfigPublication } from '../../features/sheet-tables/sheet-table-config.ts'
import { sheetTableConditionDraft, sheetTableConditionInfoFromDraft } from '../../features/sheet-tables/sheet-table-condition-draft.ts'
import { sheetFilterColumnHiddenRows, sheetSortPalette } from '../../features/sheet-sort-filter/sort-filter-engine.ts'
import { SHEET_TABLE_FILTER_COMMANDS, sheetTableAutoFilterRange, sheetTableDataRows, sheetTableFilterSource } from '../../features/sheet-tables/sheet-table-filter.ts'
import { SHEET_TABLE_COLUMN_COMMANDS, SheetTableColumnMergeConfirmationError, type SheetTableColumnCommandInput,
  type SheetTableColumnPublication } from '../../features/sheet-tables/sheet-table-columns.ts'

const props = withDefaults(defineProps<{
  open: boolean; studio: OfficeStudio; workbookId: string; sheetId: string; sourceRange: string; initialMode?: 'filter' | 'sort'
  sourcePrimary?: { row: number; column: number }; initialColumn?: number; tableId?: string; editable?: boolean
  requestSortRange?: (input: PanelSortRangeSelection) => boolean; assertCurrent?: (revision?: number) => void
}>(), { initialMode: 'filter', editable: true })
const emit = defineEmits<{ 'update:open': [open: boolean]; changed: [structure?: SheetTableConfigPublication] }>()
const formId = useId()
const { token } = theme.useToken()
const mode = ref<'filter' | 'sort'>('filter')
const address = ref(''), error = ref(''), status = ref(''), busy = ref(false)
const range = ref<CellRange>(), fields = ref<DataPanelField[]>([]), values = ref<DataPanelValue[]>([])
const revision = ref(0), columns = ref<Record<number, SheetFilterCriteria>>({}), column = ref(0)
const kind = ref<'values' | 'condition' | 'color' | 'compound' | 'tableCondition'>('values'), selectedKeys = ref<string[]>([]), search = ref(''), page = ref(0)
const tableCondition = ref(sheetTableConditionDraft())
const columnConfirmation = ref<{ action: 'insert' | 'remove'; input: SheetTableColumnCommandInput; merges: number }>()
const compoundJoin = ref<'and' | 'or'>('or'), firstCondition = ref(sheetFilterConditionDraft()), secondCondition = ref(sheetFilterConditionDraft())
const fillColors = ref<DataPanelColor[]>([]), textColors = ref<DataPanelColor[]>([])
const selectedFillColors = ref<Array<string | null>>([]), selectedTextColors = ref<string[]>([])
const operator = ref<SheetFilterConditionOperator>('equals'), valueType = ref<'text' | 'number' | 'boolean'>('text')
const expected = ref(''), second = ref(''), caseSensitive = ref(false)
const hasHeader = ref(true), locale = ref('zh-CN'), keys = ref<PanelSortKey[]>([]), hiddenCount = ref(0)
const sortOrientation = ref<SheetSortOrientation>('topToBottom'), sortCaseSensitive = ref(false), sortHintStatus = ref('')
const sortOrientations = [{ label: '从上到下（按列键排序）', value: 'topToBottom' }, { label: '从左到右（按行键排序）', value: 'leftToRight' }]
const modelReadVersion = ref(0)
const choosingRange = ref(false), sortRangeReady = ref(false), sortRangeChoice = ref<PanelSortRangeChoice>('keep')
const sortSource = ref<CellRange>(), sortPrimary = ref<{ row: number; column: number }>()
const ime = useSheetMenuComposition(), composing = ime.composing
const formDisabled = computed(() => !props.editable || busy.value)
const controlsDisabled = computed(() => formDisabled.value || composing.value)
let generation = 0, controller: AbortController | undefined
const worksheet = computed(() => {
  modelReadVersion.value
  return props.studio.getWorkbookModel(props.workbookId)?.sheets.find(item => item.id === props.sheetId)
})
const table = computed(() => {
  modelReadVersion.value
  return props.tableId ? props.studio.getWorkbookModel(props.workbookId)?.tables?.find(table => table.id === props.tableId && table.sheetId === props.sheetId) : undefined
})
const sheet = computed(() => worksheet.value && table.value ? sheetTableFilterSource(worksheet.value, table.value,
  props.studio.getWorkbookModel(props.workbookId)) : worksheet.value)
const dataRows = computed(() => table.value ? sheetTableDataRows(table.value) : undefined)
const fieldOptions = computed(() => fields.value.map(field => ({ label: field.label, value: field.column })))
const sortBounds = computed(() => range.value && dataPanelSortKeyBounds(range.value, sortOrientation.value))
const numericRowKeys = computed(() => !props.tableId && sortOrientation.value === 'leftToRight' && sortBounds.value
  ? sortBounds.value.end - sortBounds.value.start >= 16_384 : false)
const sortKeyLimit = computed(() => sortBounds.value ? 64 : 0)
const sortMethods = [{ label: '单元格值', value: 'value' }, { label: '单元格颜色', value: 'cellColor' }, { label: '字体颜色', value: 'fontColor' }]
const sortValueDirections = [{ label: '升序', value: 'ascending' }, { label: '降序', value: 'descending' }]
const sortColorDirections = computed(() => [{ label: sortOrientation.value === 'leftToRight' ? '置于左侧' : '置于顶部', value: 'ascending' },
  { label: sortOrientation.value === 'leftToRight' ? '置于右侧' : '置于底部', value: 'descending' }])
const sortPalettes = computed(() => {
  const current = sheet.value, selected = range.value, book = props.studio.getWorkbookModel(props.workbookId)
  const palettes = new Map<number, ReturnType<typeof sheetSortPalette>>()
  if (!current || !selected || !book || mode.value !== 'sort') return palettes
  for (const key of keys.value) if (key.by && !palettes.has(key.column)) palettes.set(key.column, sheetSortPalette(current, selected, key.column,
    { orientation: sortOrientation.value, hasHeader: hasHeader.value }, book))
  return palettes
})
function sortColorOptions(key: PanelSortKey) {
  const colors = sortPalettes.value.get(key.column)
  const values = new Set(key.by?.kind === 'fontColor' ? (colors?.text ?? []) : (colors?.fill ?? []))
  if (key.by) values.add(key.by.color)
  const defaultLabel = key.by?.kind === 'fontColor' ? '自动字体颜色' : '无填充颜色'
  return [...values].map(color => ({ label: color ?? defaultLabel, value: color ?? 'none', color }))
}
function changeSortMethod(key: PanelSortKey, method: unknown): void {
  if (method === 'value') { delete key.by; return }
  if (method !== 'cellColor' && method !== 'fontColor') return
  const palette = sortPalettes.value.get(key.column)
  key.by = { kind: method, color: (method === 'cellColor' ? palette?.fill : palette?.text)?.values().next().value ?? null }
}
function changeSortColor(key: PanelSortKey, color: unknown): void {
  if (!key.by || typeof color !== 'string') return
  if (color === 'none') key.by.color = null
  else if (/^#[0-9a-f]{6}$/i.test(color)) key.by.color = color
}
const filterOptions = computed(() => [{ label: '按值选择', value: 'values' }, { label: '按条件筛选', value: 'condition' },
  { label: '自定义复合条件', value: 'compound' }, { label: '按颜色筛选', value: 'color' },
  ...(props.tableId || kind.value === 'tableCondition' ? [{ label: '表格日期、动态与逻辑条件', value: 'tableCondition' }] : [])])
const tableFilterTabs = [{ label: '按值', value: 'values' }, { label: '按颜色', value: 'color' }, { label: '按条件', value: 'tableCondition' }]
const tableFilterTab = computed(() => kind.value === 'values' || kind.value === 'color' ? kind.value : 'tableCondition')
const tableMembers = ref<InstanceType<typeof SheetTableFilterItems>>()
function focusTableMembers(shown: boolean): void {
  if (shown && props.open && !tableAnchorHidden.value) tableMembers.value?.focusSearch()
}
const conditionKind = ref<'condition' | 'compound' | 'tableCondition'>('tableCondition')
function switchTableFilterTab(value: unknown): void {
  if (controlsDisabled.value || value === tableFilterTab.value) return
  if (value === 'values' || value === 'color') kind.value = value
  else if (value === 'tableCondition') kind.value = conditionKind.value
}
const recordFilter = computed(() => {
  const original = columns.value[column.value]
  return table.value && isTableRecordFilter(original) ? original : undefined
})
const manualTableItems = computed(() => !!table.value && usesManualTableItems(columns.value[column.value]))
const legacyTableItems = computed(() => {
  const rule = columns.value[column.value]
  return table.value && usesLegacyTableItems(rule) ? rule : undefined
})
const tableItems = computed(() => manualTableItems.value || !!recordFilter.value || !!legacyTableItems.value)
const selectAllRecords = ref(false)
const recordCounts = computed(() => tableRecordCounts(values.value, selectedKeys.value))
const valueTree = computed(() => buildSheetFilterValueTree(values.value, props.studio.regionalSettings.region.value))
const filteredValueTree = computed(() => searchSheetFilterValueTree(valueTree.value, search.value, values.value))
const hasDateGroups = computed(() => values.value.some(item => item.calendar !== undefined))
const valueTreeChecked = computed(() => sheetFilterValueTreeSelection(filteredValueTree.value, selectedKeys.value))
const expandedTreeKeys = ref<Array<string | number>>([])
const matched = computed(() => {
  if (tableItems.value) return tableItemSearch(values.value, search.value)
  const keys = new Set(filteredValueTree.value.flatMap(item => item.valueKeys))
  return values.value.filter(item => keys.has(item.key))
})
const checkedKeys = computed(() => new Set(selectedKeys.value))
const displayedSelection = computed(() => {
  const selected = matched.value.filter(item => checkedKeys.value.has(item.key)).length
  return { all: selected > 0 && selected === matched.value.length, partial: selected > 0 && selected < matched.value.length }
})
function updateValueSearch(query: string): void {
  search.value = query
  if (manualTableItems.value) selectedKeys.value = query ? [] : values.value.map(item => item.key)
}
const pageCount = computed(() => Math.max(1, Math.ceil(matched.value.length / 20)))
const visibleValues = computed(() => matched.value.slice(page.value * 20, (page.value + 1) * 20))
const needsValue = computed(() => !['isBlank', 'isNotBlank', 'isError'].includes(operator.value))
const needsSecond = computed(() => operator.value === 'between' || operator.value === 'notBetween')
const operators: Array<{ label: string; value: SheetFilterConditionOperator }> = [
  { label: '等于', value: 'equals' }, { label: '不等于', value: 'doesNotEqual' },
  { label: '大于', value: 'greaterThan' }, { label: '大于或等于', value: 'greaterThanOrEqual' },
  { label: '小于', value: 'lessThan' }, { label: '小于或等于', value: 'lessThanOrEqual' },
  { label: '介于', value: 'between' }, { label: '不介于', value: 'notBetween' },
  { label: '包含', value: 'contains' }, { label: '不包含', value: 'doesNotContain' },
  { label: '开头是', value: 'beginsWith' }, { label: '开头不是', value: 'doesNotBeginWith' },
  { label: '结尾是', value: 'endsWith' }, { label: '结尾不是', value: 'doesNotEndWith' },
  { label: '为空', value: 'isBlank' }, { label: '非空', value: 'isNotBlank' }, { label: '为错误值', value: 'isError' },
]

function requireRange(): CellRange {
  assertPanelCurrent(revision.value)
  if (!sheet.value) throw new Error('目标工作表已关闭。')
  if (props.tableId && !table.value) throw new Error('目标表格已移除。')
  if (table.value && address.value !== dataPanelAddress(table.value.range)) throw new Error('表格范围已更改，请重新打开表格面板。')
  const parsed = table.value ? sheetTableAutoFilterRange(table.value) : parseDataPanelRange(sheet.value, address.value)
  if (!range.value || dataPanelAddress(parsed) !== dataPanelAddress(range.value)) throw new Error('数据区域已改变，请先读取字段。')
  return parsed
}
function assertPanelCurrent(expectedRevision?: number): void {
  if (!props.open || !props.editable || composing.value) throw new Error('当前编辑器无法修改排序或筛选，请结束输入后重新打开。')
  props.assertCurrent?.(expectedRevision)
}
const { marker: filterAnchorMarker, anchored: tableAnchored, hidden: tableAnchorHidden, style: tablePopupStyle } = useSheetTableFilterAnchor(() => ({
  enabled: props.open && mode.value === 'filter', unitId: props.workbookId, sheetId: props.sheetId, tableId: props.tableId, column: props.initialColumn,
}), close, () => composing.value || busy.value || !!columnConfirmation.value)
function setFilterAnchorMarker(element: unknown) {
  filterAnchorMarker.value = element instanceof HTMLElement ? element : undefined
}
watch(tableAnchorHidden, (hidden, wasHidden) => {
  if (hidden) {
    ime.reset()
    columnConfirmation.value = undefined
    controller?.abort()
    return
  }
  if (wasHidden && props.open && tableAnchored.value && props.editable && mode.value === 'filter') {
    column.value = props.initialColumn ?? column.value
    loadFields()
  }
}, { flush: 'post' })
function close(): void {
  if (composing.value) return
  generation++; controller?.abort(); controller = undefined; busy.value = false; columnConfirmation.value = undefined
  emit('update:open', false)
}
function beginSortRange(): void {
  try {
    assertPanelCurrent()
    if (!sheet.value) throw new Error('目标工作表已关闭。')
    sortSource.value = parseDataPanelSourceRange(sheet.value, props.sourceRange)
    sortPrimary.value = props.sourcePrimary ? { ...props.sourcePrimary } : { row: sortSource.value.startRow, column: sortSource.value.startCol }
    const direction = dataPanelNativeSortMatches(sheet.value, sortSource.value) ? sheet.value.sortInfo?.orientation
      : !sheet.value.sortInfo ? sheet.value.legacySortHint?.orientation : undefined
    sortOrientation.value = direction ?? (sortSource.value.startRow === sortSource.value.endRow && sortSource.value.startCol < sortSource.value.endCol
      ? 'leftToRight' : 'topToBottom')
    revision.value = props.studio.getWorkbookRevision(props.workbookId)
    sortRangeChoice.value = 'keep'; choosingRange.value = true; error.value = ''; status.value = ''
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}
function confirmSortRange(): void {
  if (controlsDisabled.value || !sheet.value || !sortSource.value || !sortPrimary.value) return
  try {
    assertPanelCurrent(revision.value)
    if (props.studio.getWorkbookRevision(props.workbookId) !== revision.value) throw new Error('数据已更改，请关闭后重新选择排序区域。')
    const selected = prepareDataPanelSortRange(sheet.value, sortSource.value, sortRangeChoice.value, sortPrimary.value, sortOrientation.value)
    if (props.requestSortRange && !props.requestSortRange({ unitId: props.workbookId, sheetId: props.sheetId,
      expectedRevision: revision.value, sourceRange: { ...sortSource.value }, range: selected, primary: { ...sortPrimary.value } })) {
      throw new Error('排序选区已改变，请关闭后重新选择。')
    }
    address.value = dataPanelAddress(selected); sortRangeReady.value = true; choosingRange.value = false
    const draft = readDataPanelSortDraft(sheet.value, selected, sortOrientation.value)
    hasHeader.value = draft?.hasHeader ?? true
    sortCaseSensitive.value = draft?.caseSensitive ?? false
    sortHintStatus.value = draft?.unresolved ? '旧文件的排序字段无法在此选区中唯一定位，请重新选择排序键。' : ''
    keys.value = draft?.keys.length ? draft.keys : [defaultSortKey(selected)]
    loadFields()
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}
function loadColumn(): void {
  if (mode.value !== 'filter' || !sheet.value || !range.value) return
  const workbook = props.studio.getWorkbookModel(props.workbookId)
  if (!workbook) return
  selectAllRecords.value = false
  values.value = readDataPanelValues(sheet.value, range.value, column.value, workbook, dataRows.value, manualTableItems.value)
  fillColors.value = readDataPanelColors(workbook, sheet.value, range.value, column.value, 'fill', dataRows.value)
  textColors.value = readDataPanelColors(workbook, sheet.value, range.value, column.value, 'text', dataRows.value)
  const criterion = columns.value[column.value]
  conditionKind.value = criterion?.kind === 'condition' || criterion?.kind === 'compound' ? criterion.kind : 'tableCondition'
  kind.value = criterion?.kind ?? 'values'
  tableCondition.value = sheetTableConditionDraft(criterion?.kind === 'tableCondition' ? criterion.filterInfo : undefined)
  selectedKeys.value = readDataPanelSelectedValueKeys(sheet.value, range.value, column.value, values.value, criterion, workbook, dataRows.value)
  compoundJoin.value = criterion?.kind === 'compound' ? criterion.join : 'or'
  firstCondition.value = sheetFilterConditionDraft(criterion?.kind === 'compound' ? criterion.conditions[0] : criterion?.kind === 'condition' ? criterion : undefined)
  secondCondition.value = sheetFilterConditionDraft(criterion?.kind === 'compound' ? criterion.conditions[1] : undefined)
  operator.value = criterion?.kind === 'condition' ? criterion.operator : 'equals'
  const raw = criterion?.kind === 'condition' ? criterion.value : ''
  valueType.value = typeof raw === 'number' ? 'number' : typeof raw === 'boolean' ? 'boolean' : 'text'
  expected.value = raw == null ? '' : String(raw)
  second.value = criterion?.kind === 'condition' && criterion.secondValue != null ? String(criterion.secondValue) : ''
  caseSensitive.value = criterion?.kind === 'condition' && criterion.caseSensitive === true
  selectedFillColors.value = criterion?.kind === 'color' ? (criterion.cellFillColors ?? []).map(color => color === null ? null : canonicalSheetFilterColor(color)) : []
  selectedTextColors.value = criterion?.kind === 'color' && (table.value || criterion.cellFillColors === undefined) ? (criterion.cellTextColors ?? []).map(canonicalSheetFilterColor) : []
  search.value = ''; page.value = 0
}
function loadFields(): void {
  if (composing.value) return
  try {
    assertPanelCurrent()
    modelReadVersion.value++
    if (!sheet.value) throw new Error('目标工作表已关闭。')
    if (props.tableId && !table.value) throw new Error('目标表格已移除。')
    const sortingWorksheet = mode.value === 'sort' && !table.value
    const parsed = table.value ? sheetTableAutoFilterRange(table.value) : sortingWorksheet
      ? parseDataPanelSourceRange(sheet.value, address.value) : parseDataPanelRange(sheet.value, address.value)
    if (table.value) address.value = dataPanelAddress(table.value.range)
    range.value = parsed
    if (sortingWorksheet) {
      rebuildSortFields()
      revision.value = props.studio.getWorkbookRevision(props.workbookId)
      error.value = ''; status.value = sortHintStatus.value
      return
    }
    fields.value = readDataPanelFields(sheet.value, parsed, hasHeader.value)
    if (table.value) fields.value = fields.value.map((field, index) => ({ ...field, label: table.value!.columns[index]?.name ?? field.label }))
    const filter = sheet.value.autoFilter
    columns.value = filter && dataPanelAddress(filter.range) === dataPanelAddress(parsed) ? JSON.parse(JSON.stringify(filter.columns)) : {}
    if (!fields.value.some(field => field.column === column.value)) column.value = fields.value[0]!.column
    keys.value = keys.value.filter(key => fields.value.some(field => field.column === key.column))
    if (!keys.value.length) keys.value = [{ column: fields.value[0]!.column, direction: 'ascending' }]
    revision.value = props.studio.getWorkbookRevision(props.workbookId)
    hiddenCount.value = filter?.filteredRows.length ?? 0
    error.value = ''; status.value = `已读取 ${fields.value.length} 个字段；筛选条件在列之间按“并且”组合。`
    loadColumn()
  } catch (failure) { fields.value = []; values.value = []; range.value = undefined; error.value = failure instanceof Error ? failure.message : String(failure) }
}
watch(column, loadColumn)
watch(kind, (next, previous) => {
  if (tableAnchored.value && previous === 'values' && next !== 'values') search.value = ''
  if (next === 'compound' || next === 'condition' || next === 'tableCondition') conditionKind.value = next
  if (tableItems.value || next !== 'values' || previous === 'values' || !sheet.value || !range.value) return
  const criterion = columns.value[column.value]
  if (criterion && criterion.kind !== 'values' && sheetFilterColumnHiddenRows(sheet.value, range.value, column.value, criterion,
    props.studio.getWorkbookModel(props.workbookId), dataRows.value).size) selectedKeys.value = []
})
watch(search, () => { page.value = 0 })
watch([filteredValueTree, search], ([nodes, query]) => {
  const parents = (items: readonly SheetFilterValueTreeNode[]): string[] => items.flatMap(item => item.children
    ? [item.key, ...(query ? parents(item.children) : [])] : [])
  expandedTreeKeys.value = query ? parents(nodes) : []
}, { immediate: true })
const checkValueTree: TreeEmits['check'] = (_checked, info) => {
  if (!controlsDisabled.value && typeof info.node.key === 'string') selectedKeys.value = toggleSheetFilterValueTreeNode(filteredValueTree.value, selectedKeys.value, info.node.key)
}
function defaultSortKey(selected: CellRange): PanelSortKey {
  const { start, end } = dataPanelSortKeyBounds(selected, sortOrientation.value)
  const index = sortOrientation.value === 'leftToRight' ? sortPrimary.value?.row : sortPrimary.value?.column
  return { column: index !== undefined && index >= start && index <= end ? index : start, direction: 'ascending' }
}
function rebuildSortFields(): void {
  if (!sheet.value || !range.value || table.value) return
  const { start, end } = dataPanelSortKeyBounds(range.value, sortOrientation.value)
  fields.value = numericRowKeys.value ? [] : readDataPanelSortFields(sheet.value, range.value, sortOrientation.value, hasHeader.value)
  keys.value = keys.value.filter(key => key.column >= start && key.column <= end)
  if (!keys.value.length) keys.value = [defaultSortKey(range.value)]
}
function changeSortOrientation(value: unknown): void {
  if (controlsDisabled.value || value !== 'topToBottom' && value !== 'leftToRight' || sortOrientation.value === value) return
  sortOrientation.value = value
  if (!range.value) return
  keys.value = [defaultSortKey(range.value)]; sortHintStatus.value = ''; status.value = ''; error.value = ''
  rebuildSortFields()
}
watch(hasHeader, () => { if (mode.value === 'sort' && sortRangeReady.value) rebuildSortFields() })
watch(mode, value => {
  if (!props.open) return
  if (props.tableId) { if (value === 'filter') loadColumn(); return }
  if (value === 'sort') {
    sortRangeReady.value = false
    if (!choosingRange.value) beginSortRange()
  } else loadFields()
})
watch([() => props.open, () => props.studio, () => props.workbookId, () => props.sheetId, () => props.initialMode, () => props.initialColumn, () => props.tableId], () => {
  generation++; controller?.abort(); busy.value = false
  columnConfirmation.value = undefined
  if (!props.open) return
  ime.reset(); sortRangeReady.value = false; choosingRange.value = false
  mode.value = props.initialMode; hasHeader.value = true; error.value = ''; status.value = ''; keys.value = []
  sortOrientation.value = 'topToBottom'; sortCaseSensitive.value = false; sortHintStatus.value = ''; locale.value = 'zh-CN'
  range.value = undefined; fields.value = []
  if (props.initialColumn !== undefined) column.value = props.initialColumn
  else if (props.tableId && props.sourcePrimary) column.value = props.sourcePrimary.column
  if (mode.value === 'sort' && !props.tableId) { beginSortRange(); return }
  try {
    assertPanelCurrent(); modelReadVersion.value++
    if (!sheet.value) throw new Error('目标工作表已关闭。')
    if (props.tableId && !table.value) throw new Error('目标表格已移除。')
    if (table.value) {
      hasHeader.value = table.value.showHeaderRow; sortRangeReady.value = true
      keys.value = (table.value.sortInfo?.criteria ?? []).flatMap(key => {
        const index = table.value!.columns.findIndex(column => column.id === key.columnId)
        return index < 0 ? [] : [{ column: table.value!.range.startCol + index, direction: key.direction, ...(key.by ? { by: { ...key.by } } : {}) }]
      })
      locale.value = table.value.sortInfo?.locale ?? 'zh-CN'
      if (!keys.value.length) keys.value = [{ column: column.value, direction: 'ascending' }]
    }
    address.value = table.value ? dataPanelAddress(table.value.range) : sheet.value.autoFilter ? dataPanelAddress(sheet.value.autoFilter.range)
      : dataPanelAddress(prepareSmartSheetFilterRange(sheet.value, parseDataPanelSourceRange(sheet.value, props.sourceRange)))
    loadFields()
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}, { immediate: true, flush: 'sync' })
watch(() => props.editable, editable => { if (!editable) { generation++; controller?.abort(); controller = undefined; busy.value = false } }, { flush: 'sync' })
watch(() => props.studio, (studio, _previous, cleanup) => {
  const subscription = studio.events.addEvent('FormulaCalculationResultApplied', event => {
    if (!props.open || event.unitId !== props.workbookId || event.baseRevision !== revision.value
      || event.modelRevision !== studio.getWorkbookRevision(props.workbookId)
      || event.historyGeneration !== studio.editor.history.captureSavepoint(props.workbookId).generation) return
    try {
      assertPanelCurrent()
      modelReadVersion.value++
      revision.value = event.modelRevision
      hiddenCount.value = table.value?.autoFilter?.filteredRows.length ?? worksheet.value?.autoFilter?.filteredRows.length ?? 0
    } catch { /* A changed author/selection/permission owner keeps the old draft stale. */ }
  })
  cleanup(() => subscription.dispose())
}, { immediate: true })
onBeforeUnmount(() => { generation++; controller?.abort() })

function configure(columnsInput: Record<number, SheetFilterCriteria>, remove = false): boolean {
  const selectedRange = requireRange()
  const expectedRevision = revision.value
  const studio = props.studio, unitId = props.workbookId, sheetId = props.sheetId, userId = studio.currentUserId
  const model = studio.getWorkbookModel(unitId), historyGeneration = studio.editor.history.captureSavepoint(unitId).generation
  const assertCurrent = () => {
    assertPanelCurrent(expectedRevision)
    if (props.studio !== studio || props.workbookId !== unitId || props.sheetId !== sheetId || studio.currentUserId !== userId
      || studio.getWorkbookModel(unitId) !== model || studio.editor.history.captureSavepoint(unitId).generation !== historyGeneration) {
      throw new Error('筛选的工作簿、用户或内容版本已更改，请重新执行。')
    }
  }
  assertCurrent()
  const accepted = props.tableId ? props.studio.executeCommandSync(SHEET_TABLE_FILTER_COMMANDS.configure, bindWorkbookCommandGuard({ unitId,
    sheetId, tableId: props.tableId, columns: columnsInput, remove, expectedRevision, expectedHistoryGeneration: historyGeneration,
    expectedUserId: userId, host: 'workbench' }, assertCurrent))
    : props.studio.executeCommandSync(CONFIGURE_SHEET_FILTER_COMMAND, bindWorkbookCommandGuard({ unitId,
      sheetId, range: remove ? null : selectedRange, columns: columnsInput, expectedRevision }, assertCurrent))
  if (!accepted) return false
  loadFields(); emit('changed')
  return true
}
function reapplyTableFilter(): void {
  if (controlsDisabled.value || !props.tableId) return
  try {
    requireRange()
    props.studio.executeCommandSync(SHEET_TABLE_FILTER_COMMANDS.reapply, bindWorkbookCommandGuard({ unitId: props.workbookId, sheetId: props.sheetId,
      tableId: props.tableId, expectedRevision: revision.value, expectedHistoryGeneration: props.studio.editor.history.captureSavepoint(props.workbookId).generation,
      expectedUserId: props.studio.currentUserId, host: 'workbench' }, () => assertPanelCurrent(revision.value)))
    loadFields(); emit('changed'); status.value = `表格筛选已重新应用，隐藏 ${hiddenCount.value} 行。`
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}
function runTableColumn(action: 'left' | 'right' | 'remove'): void {
  if (controlsDisabled.value || !table.value) return
  try {
    requireRange()
    publishTableColumn(action === 'remove' ? 'remove' : 'insert', { unitId: props.workbookId, sheetId: props.sheetId, tableId: table.value.id,
      index: column.value + (action === 'right' ? 1 : 0), count: 1, host: 'workbench', expectedRevision: revision.value,
      expectedHistoryGeneration: props.studio.editor.history.captureSavepoint(props.workbookId).generation, expectedUserId: props.studio.currentUserId })
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}
function receiveTableRowChange(structure?: SheetTableColumnPublication): void {
  if (structure) { emit('changed', structure); close() }
  else { loadFields(); emit('changed') }
}
function receiveTableConfigChange(structure: SheetTableConfigPublication): void { emit('changed', structure); close() }
function publishTableColumn(action: 'insert' | 'remove', input: SheetTableColumnCommandInput): void {
  const version = generation, studio = props.studio
  assertPanelCurrent(input.expectedRevision)
  try {
    const changed = studio.executeCommandSync(SHEET_TABLE_COLUMN_COMMANDS[action], bindWorkbookCommandGuard(input, () => {
      assertPanelCurrent(input.expectedRevision)
      if (version !== generation || props.studio !== studio || props.workbookId !== input.unitId || props.sheetId !== input.sheetId || props.tableId !== input.tableId) throw new Error('表格列宿主已切换。')
    }))
    if (!changed || version !== generation || props.studio !== studio || props.workbookId !== input.unitId || props.sheetId !== input.sheetId || props.tableId !== input.tableId) return
    const table = studio.getWorkbookModel(input.unitId)?.tables?.find(table => table.id === input.tableId && table.sheetId === input.sheetId)
    const nextRevision = studio.getWorkbookRevision(input.unitId)
    if (table && nextRevision === (input.expectedRevision ?? -1) + 1 && studio.currentUserId === input.expectedUserId
      && studio.editor.history.captureSavepoint(input.unitId).generation === input.expectedHistoryGeneration) {
      emit('changed', { unitId: input.unitId, sheetId: table.sheetId, tableId: table.id, baseRevision: input.expectedRevision!, revision: nextRevision,
        historyGeneration: input.expectedHistoryGeneration!, userId: studio.currentUserId, range: { ...table.range }, columnIds: table.columns.map(column => column.id),
        primary: { row: table.range.startRow, column: Math.min(input.index, table.range.endCol) } })
    }
    close()
  } catch (failure) {
    if (failure instanceof SheetTableColumnMergeConfirmationError && !input.dismantlePartialMerges) {
      columnConfirmation.value = { action, input: { ...input }, merges: failure.ranges.length }; return
    }
    throw failure
  }
}
function confirmTableColumn(): void {
  const confirmation = columnConfirmation.value
  if (!confirmation || controlsDisabled.value) return
  try { publishTableColumn(confirmation.action, { ...confirmation.input, dismantlePartialMerges: true }) }
  catch (failure) { columnConfirmation.value = undefined; error.value = failure instanceof Error ? failure.message : String(failure) }
}
function runFilter(action: 'apply' | 'clear-column' | 'clear-all' | 'remove', closeAfter = false): void {
  if (controlsDisabled.value) return
  try {
    let next = { ...columns.value }
    if (action === 'apply') {
      let criterion: SheetFilterCriteria | undefined
      if (kind.value === 'values') {
        const original = columns.value[column.value]
        criterion = recordFilter.value
          ? tableRecordFilterFromDraft(recordFilter.value, values.value, selectedKeys.value, selectAllRecords.value)
          : legacyTableItems.value ? legacyTableFilterFromDraft(legacyTableItems.value, values.value, selectedKeys.value, selectAllRecords.value,
            legacyTableItems.value.recordSelection && sheet.value && dataRows.value
              ? hiddenLegacyTableRecords(sheet.value, requireRange(), column.value, props.studio.getWorkbookModel(props.workbookId),
                dataRows.value, legacyTableItems.value, values.value) : [])
          : manualTableItems.value ? tableManualFilterFromDraft(values.value, selectedKeys.value)
          : { kind: 'values', selectedItems: matched.value.filter(item => checkedKeys.value.has(item.key)).map(item => item.value),
          ...(original?.kind === 'values' && original.comparison === 'tableText' ? { comparison: 'tableText' as const } : {}) }
      }
      else if (kind.value === 'condition') criterion = { kind: 'condition', operator: operator.value, ...(needsValue.value ? { value: parseDataPanelScalar(expected.value, valueType.value) } : {}), ...(needsSecond.value ? { secondValue: parseDataPanelScalar(second.value, valueType.value) } : {}), caseSensitive: caseSensitive.value }
      else if (kind.value === 'compound') criterion = sheetCompoundFilterFromDrafts(compoundJoin.value, [firstCondition.value, secondCondition.value])
      else if (kind.value === 'tableCondition') criterion = { kind: 'tableCondition', filterInfo: sheetTableConditionInfoFromDraft(tableCondition.value) }
      else if (table.value) criterion = tableColorFilterFromDraft(fillColors.value, textColors.value, selectedFillColors.value, selectedTextColors.value)
      else if (selectedFillColors.value.length) criterion = { kind: 'color', cellFillColors: [...selectedFillColors.value] }
      else if (selectedTextColors.value.length) criterion = { kind: 'color', cellTextColors: [...selectedTextColors.value] }
      if (table.value && kind.value === 'values') {
        const original = columns.value[column.value]
        const unchanged = original === criterion || (original?.kind === 'values' && original.comparison === 'tableText'
          && original.selectionMode !== 'exclude' && criterion?.kind === 'values' && criterion.comparison === 'tableText'
          && original.selectedItems.length === criterion.selectedItems.length
          && original.selectedItems.every((item, index) => criterion.selectedItems[index] === item))
        if (unchanged) {
          requireRange()
          if (closeAfter) close()
          else status.value = '筛选条件未更改。'
          return
        }
      }
      if (criterion) next[column.value] = criterion
      else delete next[column.value]
    } else if (action === 'clear-column') delete next[column.value]
    else next = {}
    const version = generation
    if (!configure(next, action === 'remove') || version !== generation) return
    if (closeAfter) { close(); return }
    status.value = action === 'remove' ? (props.tableId ? '已移除表格筛选并隐藏筛选按钮。' : '已移除筛选区域。') : `筛选已应用，隐藏 ${hiddenCount.value} 行；手动隐藏的行保持不变。`
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}
function selectMatched(select: boolean): void {
  if (controlsDisabled.value) return
  selectAllRecords.value = (!!recordFilter.value || !!legacyTableItems.value) && select && !search.value
  selectedKeys.value = recordFilter.value || legacyTableItems.value ? selectDisplayedTableRecords(selectedKeys.value, matched.value, select)
    : select ? matched.value.map(item => item.key) : []
}
function filterOnly(key: unknown): void {
  if (controlsDisabled.value || tableItems.value || kind.value !== 'values' || typeof key !== 'string') return
  const values = sheetFilterOnlyValueKeys(filteredValueTree.value, key)
  if (values?.length) selectedKeys.value = values
}
function toggle(key: string): void {
  if (controlsDisabled.value) return
  selectAllRecords.value = false
  selectedKeys.value = selectedKeys.value.includes(key) ? selectedKeys.value.filter(value => value !== key) : [...selectedKeys.value, key]
}
function toggleColor(item: DataPanelColor, target: 'fill' | 'text'): void {
  if (controlsDisabled.value) return
  if (target === 'fill') {
    selectedFillColors.value = selectedFillColors.value.includes(item.value) ? selectedFillColors.value.filter(value => value !== item.value) : [...selectedFillColors.value, item.value]
    selectedTextColors.value = []
  } else if (item.value !== null) {
    selectedTextColors.value = selectedTextColors.value.includes(item.value) ? selectedTextColors.value.filter(value => value !== item.value) : [...selectedTextColors.value, item.value]
    selectedFillColors.value = []
  }
}
const sortHost = ref<HTMLElement>()
const sortDrag = shallowRef<{ pointer: number; host: HTMLElement; source: number; target: number }>()
function cancelSortDrag(event?: PointerEvent): void {
  const drag = sortDrag.value
  if (!drag || event && drag.pointer !== event.pointerId) return
  sortDrag.value = undefined
  if (drag.host.hasPointerCapture(drag.pointer)) drag.host.releasePointerCapture(drag.pointer)
}
function onPanelKey(event: KeyboardEvent): void {
  if (sortDrag.value && event.key === 'Escape') {
    event.preventDefault(); event.stopPropagation(); cancelSortDrag()
  } else if (ime.blocked(event) && (event.key === 'Escape' || event.key === 'Enter')) event.stopPropagation()
}
function moveSortKey(source: number, target: number): void {
  const item = keys.value[source]
  if (!item || !keys.value[target] || source === target || controlsDisabled.value || sortDrag.value) return
  const next = [...keys.value]
  next.splice(source, 1); next.splice(target, 0, item)
  keys.value = next
  sortHost.value?.querySelector<HTMLElement>(`[data-sort-index="${target}"] .sort-grip`)?.focus({ preventScroll: true })
}
function startSortDrag(event: PointerEvent, source: number): void {
  const host = sortHost.value
  if (!host || !event.isPrimary || event.button !== 0 || controlsDisabled.value || keys.value.length < 2 || sortDrag.value) return
  host.setPointerCapture(event.pointerId)
  sortDrag.value = { pointer: event.pointerId, host, source, target: source }
}
function updateSortDrag(event: PointerEvent): void {
  const drag = sortDrag.value
  if (!drag || drag.pointer !== event.pointerId) return
  const row = drag.host.ownerDocument.elementFromPoint(event.clientX, event.clientY)?.closest<HTMLElement>('[data-sort-index]')
  const target = row && drag.host.contains(row) ? Number(row.dataset.sortIndex) : -1
  if (target !== drag.target) sortDrag.value = { ...drag, target }
}
function finishSortDrag(event: PointerEvent): void {
  updateSortDrag(event)
  const drag = sortDrag.value
  if (!drag || drag.pointer !== event.pointerId) return
  cancelSortDrag()
  moveSortKey(drag.source, drag.target)
}
watch([controlsDisabled, sortHost, mode, sortOrientation, revision, () => props.open, () => props.sheetId, () => props.workbookId,
  () => keys.value.slice()], () => cancelSortDrag(), { flush: 'sync' })
onBeforeUnmount(() => cancelSortDrag())
function addSortKey(): void {
  const bounds = sortBounds.value
  if (controlsDisabled.value || !bounds || keys.value.length >= sortKeyLimit.value) return
  const used = new Set(keys.value.filter(key => !key.by).map(key => key.column))
  let column = bounds.start
  while (column <= bounds.end && used.has(column)) column++
  keys.value.push({ column: column <= bounds.end ? column : bounds.start, direction: 'ascending' })
}
function changeSortRow(key: PanelSortKey, value: string | number | null): void {
  if (typeof value === 'number' && Number.isSafeInteger(value)) key.column = value - 1
}
async function applySort(quickDirection?: 'ascending' | 'descending'): Promise<void> {
  if (quickDirection && (!table.value || mode.value !== 'filter' || !props.editable)) return
  if (sortDrag.value || controlsDisabled.value || choosingRange.value || !sortRangeReady.value) return
  const version = generation
  const task = new AbortController(); controller = task; busy.value = true; error.value = ''
  try {
    const selectedRange = requireRange()
    if (revision.value !== props.studio.getWorkbookRevision(props.workbookId)) throw new Error('数据已更改，请重新读取数据区域后再排序。')
    const orientation = sortOrientation.value
    if (!props.tableId && (orientation === 'leftToRight' ? selectedRange.endCol - selectedRange.startCol : selectedRange.endRow - selectedRange.startRow)
      <= Number(hasHeader.value)) throw new RangeError('排序区域需要至少两行或两列数据，不包含标题。')
    const sortKeys = quickDirection ? [{ column: column.value, direction: quickDirection }] : keys.value
    const criteria = prepareDataPanelSort(selectedRange, sortKeys, orientation)
    const worksheet = FOffice.newAPI(props.studio).getWorkbook(props.workbookId)?.getSheetBySheetId(props.sheetId)
    if (!worksheet) throw new Error('目标工作表已关闭。')
    const expectedRevision = revision.value
    const sortOptions = { hasHeader: hasHeader.value, locale: locale.value, signal: task.signal,
      assertCurrent: () => {
        task.signal.throwIfAborted()
        if (version !== generation) throw new Error('排序请求已被替换，旧结果没有应用。')
        assertPanelCurrent(expectedRevision)
      }, onProgress: (progress: import('../../compute/protocol.ts').ComputeProgress) => { if (version === generation && props.editable) status.value = `正在排序：${progress.processed.toLocaleString()} / ${progress.total.toLocaleString()}` } }
    if (props.tableId) {
      const target = worksheet.getTableById(props.tableId)
      if (!target) throw new Error('排序的表格已移除。')
      await target.sort(criteria, sortOptions)
    } else await worksheet.sortRange(dataPanelAddress(selectedRange), criteria, { ...sortOptions, orientation, caseSensitive: sortCaseSensitive.value })
    if (version !== generation) return
    if (quickDirection) { emit('changed'); close(); return }
    sortHintStatus.value = ''; loadFields(); status.value = '已完成排序，可通过文档撤销恢复。'; emit('changed')
  } catch (failure) { if (version === generation) {
    if (task.signal.aborted) status.value = '已取消排序。'
    else error.value = failure instanceof Error ? failure.message : String(failure)
  } }
  finally { if (version === generation) { busy.value = false; controller = undefined } }
}
</script>

<template>
  <Modal :open="open && !tableAnchorHidden" :title="choosingRange ? '排序区域' : table ? `${table.name} · 排序与筛选` : '排序与筛选'" :footer="null" :width="choosingRange || tableAnchored ? 400 : 700" :mask="!tableAnchored" :style="tablePopupStyle" :keyboard="!composing && !sortDrag" :after-open-change="focusTableMembers" @cancel="close">
    <Form v-if="!tableAnchorHidden" layout="vertical" class="sheet-data-panel" :class="{ 'sheet-data-panel-anchored': tableAnchored }" :style="{ '--data-border': token.colorBorderSecondary, '--data-error': token.colorError }"
      :disabled="formDisabled" :aria-busy="busy" @submit.prevent @compositionstart="ime.start" @compositionend="ime.end" @keydown.capture="onPanelKey">
      <span v-if="tableAnchored" :ref="setFilterAnchorMarker" hidden />
      <p v-if="error" class="data-error" role="alert">{{ error }}</p><p v-if="status" :class="{ 'table-filter-status': tableAnchored }" role="status">{{ status }}</p>
      <template v-if="choosingRange">
        <p>请选择保留当前选区，或扩展到相邻的连续数据区域。</p>
        <FormItem label="排序区域选择" name="sortRangeChoice">
          <RadioGroup v-model:value="sortRangeChoice" aria-label="排序区域选择" :disabled="controlsDisabled">
            <Radio value="keep">保持当前选区</Radio><Radio value="extend">扩展选定区域</Radio>
          </RadioGroup>
        </FormItem>
        <FormItem label="排序方向" :html-for="`${formId}-range-orientation`"><Select :id="`${formId}-range-orientation`" v-model:value="sortOrientation" aria-label="排序方向" :disabled="controlsDisabled" :options="sortOrientations" /></FormItem>
        <div class="data-actions"><Button :disabled="composing" @click="close">取消</Button><Button type="primary" :disabled="controlsDisabled" @click="confirmSortRange">确认区域</Button></div>
      </template>
      <template v-else>
      <template v-if="!tableAnchored || !fields.length">
      <Segmented v-model:value="mode" :options="[{ label: '筛选设置', value: 'filter' }, { label: '排序设置', value: 'sort' }]" :disabled="controlsDisabled" aria-label="筛选或排序设置" />
      <p v-if="table">只处理此表格的数据行，标题行和汇总行保持原位。</p>
      <FormItem label="数据区域" class="data-source-range"><Input v-model:value="address" aria-label="排序筛选数据区域" :readonly="!!table" :disabled="formDisabled" placeholder="A1:C20" @press-enter="loadFields" /></FormItem>
      <Button class="data-reload" :disabled="controlsDisabled" @click="loadFields">读取字段</Button>
      <div v-if="table" class="table-settings-block">
      <SheetTableConfigFields v-if="table" :studio="studio" :unit-id="workbookId" :sheet-id="sheetId" :table="table" :revision="revision" :column="column"
        :host-open="open" :disabled="formDisabled" :blocked="composing" :assert-current="assertPanelCurrent" @changed="receiveTableConfigChange" @completed="close" @error="message => { error = message }" />
      <SheetTableConvertFields v-if="tableId" :studio="studio" :unit-id="workbookId" :sheet-id="sheetId" :table-id="tableId" :table="table" :revision="revision"
        :host-open="open" :disabled="formDisabled" :blocked="composing" :assert-current="assertPanelCurrent" @changed="receiveTableConfigChange" @converted="close" @error="message => { error = message }" />
      </div>
      </template>
      <template v-if="fields.length && mode === 'filter'">
        <FormItem v-if="!tableAnchored" label="筛选字段" name="filter-field"><Select v-model:value="column" aria-label="筛选字段" :options="fieldOptions" :disabled="controlsDisabled" /></FormItem>
        <div v-if="table && editable" :class="tableAnchored ? 'table-column-actions' : 'data-actions'" role="group" aria-label="表格列操作">
          <Button :type="tableAnchored ? 'text' : 'default'" :disabled="controlsDisabled" @click="runTableColumn('left')">
            <ArrowLeftToLine v-if="tableAnchored" :size="20" aria-hidden="true" />{{ tableAnchored ? '向左插入 1 个表格列' : '在左侧插入表格列' }}
          </Button>
          <Button :type="tableAnchored ? 'text' : 'default'" :disabled="controlsDisabled" @click="runTableColumn('right')">
            <ArrowRightToLine v-if="tableAnchored" :size="20" aria-hidden="true" />{{ tableAnchored ? '向右插入 1 个表格列' : '在右侧插入表格列' }}
          </Button>
          <Button :type="tableAnchored ? 'text' : 'default'" :danger="!tableAnchored" :disabled="controlsDisabled || table.columns.length <= 1" @click="runTableColumn('remove')">
            <Trash2 v-if="tableAnchored" :size="20" aria-hidden="true" />{{ tableAnchored ? '删除表格列' : '删除此表格列' }}
          </Button>
        </div>
        <div v-if="table && editable" class="table-quick-sort" role="group" aria-label="按当前筛选字段排序">
          <Button :disabled="controlsDisabled" @click="applySort('ascending')"><ArrowDownAZ v-if="tableAnchored" :size="16" aria-hidden="true" />升序</Button>
          <Button :disabled="controlsDisabled" @click="applySort('descending')"><ArrowUpAZ v-if="tableAnchored" :size="16" aria-hidden="true" />降序</Button>
          <Button v-if="busy" :disabled="composing" @click="controller?.abort()">取消排序</Button>
        </div>
        <Segmented v-if="tableAnchored" block :value="tableFilterTab" :options="tableFilterTabs" :disabled="controlsDisabled" aria-label="表格筛选方式" @update:value="switchTableFilterTab" />
        <template v-else>
        <div v-if="table" class="table-row-block">
        <SheetTableRowFields :studio="studio" :unit-id="workbookId" :sheet-id="sheetId" :table="table" :column="column" :primary="sourcePrimary"
          :revision="revision" :disabled="formDisabled" :blocked="composing" :assert-current="assertPanelCurrent" @changed="receiveTableRowChange" @error="message => { error = message }" />
        </div>
        <FormItem label="筛选方式" name="filter-kind"><Select v-model:value="kind" aria-label="筛选方式" :disabled="controlsDisabled" :options="filterOptions" /></FormItem>
        </template>
        <div class="table-filter-body">
        <SheetTableFilterItems v-if="tableAnchored && tableItems && kind === 'values'" ref="tableMembers" :key="column"
          :items="matched" :selected="checkedKeys" :search="search" :counts="recordCounts" :selection="displayedSelection" :disabled="controlsDisabled"
          @search="updateValueSearch" @select="selectMatched" @toggle="toggle" />
        <template v-else-if="kind === 'values'">
          <FormItem label="搜索筛选值"><Input autofocus :value="search" aria-label="搜索筛选值" placeholder="搜索字段值" @update:value="updateValueSearch" /></FormItem>
          <div class="data-actions"><Button size="small" :disabled="controlsDisabled" @click="selectMatched(true)">全选</Button><Button size="small" :disabled="controlsDisabled" @click="selectMatched(false)">全不选</Button>
            <span v-if="tableItems" aria-live="polite">{{ recordCounts.selected }} / {{ recordCounts.total }} 行</span>
            <span v-else>{{ matched.filter(item => checkedKeys.has(item.key)).length }} / {{ matched.length }} 个值</span></div>
          <div v-if="tableItems" class="data-values table-items" role="group" aria-label="表格筛选成员">
            <Checkbox :checked="displayedSelection.all" :indeterminate="displayedSelection.partial" :disabled="controlsDisabled || !matched.length"
              aria-label="全选" @change="selectMatched(!displayedSelection.all)">全选</Checkbox>
            <Checkbox v-for="item in visibleValues" :key="item.key" :checked="checkedKeys.has(item.key)" :disabled="controlsDisabled"
              :aria-label="item.label" @change="toggle(item.key)">
              <span class="table-member-name" :title="item.label">{{ item.label }}</span>
              <span class="data-value-count" aria-hidden="true"> ({{ item.count }})</span>
            </Checkbox>
          </div>
          <div v-if="tableItems && pageCount > 1" class="data-actions">
            <Button size="small" :disabled="controlsDisabled || page === 0" @click="page--">上一页</Button>
            <span>{{ page + 1 }} / {{ pageCount }}</span>
            <Button size="small" :disabled="controlsDisabled || page + 1 >= pageCount" @click="page++">下一页</Button>
          </div>
          <FormItem v-else-if="!tableItems && hasDateGroups" label="筛选值分组">
            <Tree v-model:expanded-keys="expandedTreeKeys" class="data-value-tree" checkable check-strictly :selectable="false"
              :checked-keys="valueTreeChecked" :tree-data="filteredValueTree" :height="240" :disabled="controlsDisabled" aria-label="筛选值分组" @check="checkValueTree">
              <template #titleRender="{ key, title, count }">
                <span class="data-filter-member"><span>{{ title }}</span><span class="data-value-count">({{ count }})</span>
                  <Button type="link" size="small" class="data-filter-only" :aria-label="`仅筛选 ${title}`" :disabled="controlsDisabled"
                    @keydown.stop @click.stop="filterOnly(key)">仅筛选</Button>
                </span>
              </template>
            </Tree>
          </FormItem>
          <template v-else-if="!tableItems">
            <div class="data-values">
              <div v-for="item in visibleValues" :key="item.key" class="data-filter-member">
                <Checkbox :checked="checkedKeys.has(item.key)" :disabled="controlsDisabled" @change="toggle(item.key)">{{ item.label }}</Checkbox>
                <span class="data-value-count">({{ item.count }})</span>
                <Button type="link" size="small" class="data-filter-only" :aria-label="`仅筛选 ${item.label}`" :disabled="controlsDisabled"
                  @click="filterOnly(`value:${item.key}`)">仅筛选</Button>
              </div>
            </div>
            <div class="data-actions"><Button size="small" :disabled="controlsDisabled || page === 0" @click="page--">上一页</Button><span>{{ page + 1 }} / {{ pageCount }}</span><Button size="small" :disabled="controlsDisabled || page + 1 >= pageCount" @click="page++">下一页</Button></div>
          </template>
        </template>
        <template v-else-if="kind === 'condition'">
          <FormItem label="条件" name="filter-operator"><Select v-model:value="operator" aria-label="筛选条件" :disabled="controlsDisabled" :options="operators" /></FormItem>
          <FormItem v-if="needsValue" label="比较值类型" name="filter-value-type"><Select v-model:value="valueType" aria-label="比较值类型" :disabled="controlsDisabled" :options="[{ label: '文本', value: 'text' }, { label: '数值或日期序号', value: 'number' }, { label: '逻辑值', value: 'boolean' }]" /></FormItem>
          <FormItem v-if="needsValue" label="比较值"><Input v-model:value="expected" aria-label="筛选比较值" /></FormItem><FormItem v-if="needsSecond" label="第二个比较值"><Input v-model:value="second" aria-label="筛选第二个比较值" /></FormItem>
          <FormItem :label="null"><Checkbox v-model:checked="caseSensitive" :disabled="controlsDisabled">区分大小写</Checkbox></FormItem>
        </template>
        <template v-else-if="kind === 'compound'">
          <SheetFilterConditionFields v-model:draft="firstCondition" :index="1" :disabled="formDisabled" :blocked="composing" />
          <FormItem label="条件连接"><RadioGroup v-model:value="compoundJoin" aria-label="自定义条件连接" :disabled="controlsDisabled">
            <Radio value="and">并且</Radio><Radio value="or">或者</Radio>
          </RadioGroup></FormItem>
          <SheetFilterConditionFields v-model:draft="secondCondition" :index="2" :disabled="formDisabled" :blocked="composing" />
          <p>文本条件中，? 匹配一个字符，* 匹配任意数量的字符。</p>
        </template>
        <SheetTableConditionFields v-else-if="kind === 'tableCondition'" v-model:draft="tableCondition" :compact="tableAnchored" :disabled="formDisabled" :blocked="composing" />
        <SheetTableFilterColors v-else-if="table" :fills="fillColors" :texts="textColors" :selected-fills="selectedFillColors"
          :selected-texts="selectedTextColors" :disabled="controlsDisabled" @toggle="toggleColor" />
        <template v-else>
          <FormItem label="填充颜色">
            <div class="data-values"><Checkbox v-for="item in fillColors" :key="item.key" :aria-label="`填充颜色 ${item.label}`" :checked="selectedFillColors.includes(item.value)" :disabled="controlsDisabled" @change="toggleColor(item, 'fill')">
              <span class="data-color-swatch" :style="{ background: item.value ?? token.colorBgContainer }" aria-hidden="true" />{{ item.label }}
            </Checkbox><span v-if="!fillColors.length">没有可选颜色</span></div>
          </FormItem>
          <FormItem label="文字颜色">
            <div class="data-values"><Checkbox v-for="item in textColors" :key="item.key" :aria-label="`文字颜色 ${item.label}`" :checked="item.value !== null && selectedTextColors.includes(item.value)" :disabled="controlsDisabled" @change="toggleColor(item, 'text')">
              <span class="data-color-swatch" :style="{ background: item.value ?? token.colorText }" aria-hidden="true" />{{ item.label }}
            </Checkbox><span v-if="!textColors.length">没有可选颜色</span></div>
          </FormItem>
        </template>
        </div>
        <div v-if="tableAnchored" class="data-actions table-confirm-actions">
          <Button :disabled="controlsDisabled || !columns[column]" @click="runFilter('clear-column', true)">清除筛选</Button>
          <Button :disabled="composing" @click="close">取消</Button>
          <Button type="primary" :disabled="controlsDisabled" @click="runFilter('apply', true)">确认</Button>
        </div>
        <template v-if="tableAnchored">
          <div v-if="tableItems && kind === 'values'" class="data-actions">
            <Button size="small" :disabled="controlsDisabled" @click="selectMatched(true)">全选</Button>
            <Button size="small" :disabled="controlsDisabled" @click="selectMatched(false)">全不选</Button>
            <span aria-live="polite">{{ recordCounts.selected }} / {{ recordCounts.total }} 行</span>
          </div>
        <FormItem label="筛选字段" name="filter-field"><Select v-model:value="column" aria-label="筛选字段" :options="fieldOptions" :disabled="controlsDisabled" /></FormItem>
        <FormItem label="筛选方式" name="filter-kind"><Select v-model:value="kind" aria-label="筛选方式" :disabled="controlsDisabled" :options="filterOptions" /></FormItem>
      <Segmented v-model:value="mode" :options="[{ label: '筛选设置', value: 'filter' }, { label: '排序设置', value: 'sort' }]" :disabled="controlsDisabled" aria-label="筛选或排序设置" />
      <p v-if="table">只处理此表格的数据行，标题行和汇总行保持原位。</p>
      <FormItem label="数据区域" class="data-source-range"><Input v-model:value="address" aria-label="排序筛选数据区域" :readonly="!!table" :disabled="formDisabled" placeholder="A1:C20" @press-enter="loadFields" /></FormItem>
      <Button class="data-reload" :disabled="controlsDisabled" @click="loadFields">读取字段</Button>
      <div v-if="table" class="table-settings-block">
      <SheetTableConfigFields v-if="table" :studio="studio" :unit-id="workbookId" :sheet-id="sheetId" :table="table" :revision="revision" :column="column"
        :host-open="open" :disabled="formDisabled" :blocked="composing" :assert-current="assertPanelCurrent" @changed="receiveTableConfigChange" @completed="close" @error="message => { error = message }" />
      <SheetTableConvertFields v-if="tableId" :studio="studio" :unit-id="workbookId" :sheet-id="sheetId" :table-id="tableId" :table="table" :revision="revision"
        :host-open="open" :disabled="formDisabled" :blocked="composing" :assert-current="assertPanelCurrent" @changed="receiveTableConfigChange" @converted="close" @error="message => { error = message }" />
      </div>
        <div v-if="table" class="table-row-block">
        <SheetTableRowFields :studio="studio" :unit-id="workbookId" :sheet-id="sheetId" :table="table" :column="column" :primary="sourcePrimary"
          :revision="revision" :disabled="formDisabled" :blocked="composing" :assert-current="assertPanelCurrent" @changed="receiveTableRowChange" @error="message => { error = message }" />
        </div>
        </template>
        <div class="data-actions"><Button type="primary" :disabled="controlsDisabled" @click="runFilter('apply')">应用筛选</Button><Button :disabled="controlsDisabled || (!!table && !columns[column])" @click="runFilter('clear-column')">清除此列条件</Button><Button :disabled="controlsDisabled" @click="runFilter('clear-all')">清除全部条件</Button><Button v-if="table" :disabled="controlsDisabled" @click="reapplyTableFilter">重新应用筛选</Button><Button danger :disabled="controlsDisabled" @click="runFilter('remove')">{{ table ? '移除表格筛选' : '移除筛选区域' }}</Button></div>
      </template>
      <template v-if="range && sortRangeReady && mode === 'sort'">
        <FormItem v-if="!table" label="排序方向" :html-for="`${formId}-sort-orientation`"><Select :id="`${formId}-sort-orientation`" :value="sortOrientation" aria-label="排序方向" :disabled="controlsDisabled" :options="sortOrientations" @update:value="changeSortOrientation" /></FormItem>
        <FormItem :label="sortOrientation === 'leftToRight' ? '数据包含标题列' : '数据包含标题行'"><Switch v-model:checked="hasHeader" :aria-label="sortOrientation === 'leftToRight' ? '排序包含标题列' : '排序包含标题行'" :disabled="controlsDisabled || !!table" /></FormItem>
        <FormItem v-if="!table" label="区分大小写"><Switch v-model:checked="sortCaseSensitive" aria-label="排序区分大小写" :disabled="controlsDisabled" /></FormItem>
        <FormItem label="比较语言" name="sort-locale"><Select v-model:value="locale" aria-label="排序比较语言" :disabled="controlsDisabled" :options="[{ label: '中文', value: 'zh-CN' }, { label: '英语', value: 'en-US' }]" /></FormItem>
        <div ref="sortHost" class="sort-conditions" @pointermove="updateSortDrag" @pointerup="finishSortDrag"
          @pointercancel="cancelSortDrag" @lostpointercapture="cancelSortDrag">
        <div v-for="(key, index) in keys" :key="index" class="data-sort-key" :data-sort-index="index"
          :class="{ 'data-sort-key-color': key.by, 'sort-drop-before': sortDrag?.target === index && sortDrag.source > index,
            'sort-drop-after': sortDrag?.target === index && sortDrag.source < index }">
          <Button type="text" size="small" class="sort-grip" :aria-label="`拖动排序条件 ${index + 1}`" :disabled="controlsDisabled || keys.length < 2"
            @pointerdown="startSortDrag($event, index)" @keydown.up.prevent.stop="moveSortKey(index, index - 1)"
            @keydown.down.prevent.stop="moveSortKey(index, index + 1)"><GripVertical :size="14" /></Button>
          <FormItem class="data-sort-item" :label="`${sortOrientation === 'leftToRight' ? '排序行键' : '排序列键'} ${index + 1}`" :html-for="`${formId}-field-${index}`">
            <InputNumber v-if="numericRowKeys && sortBounds" :id="`${formId}-field-${index}`" :value="key.column + 1" :min="sortBounds.start + 1" :max="sortBounds.end + 1" :precision="0" aria-label="排序行号" :disabled="controlsDisabled" @update:value="value => changeSortRow(key, value ?? null)" />
            <Select v-else :id="`${formId}-field-${index}`" v-model:value="key.column" aria-label="排序键" :disabled="controlsDisabled" :options="fieldOptions" />
          </FormItem>
          <FormItem class="data-sort-item" :label="`排序依据 ${index + 1}`" :html-for="`${formId}-method-${index}`"><Select :id="`${formId}-method-${index}`" :value="key.by?.kind ?? 'value'" :aria-label="`排序依据 ${index + 1}`" :disabled="controlsDisabled" :options="sortMethods" @update:value="value => changeSortMethod(key, value)" /></FormItem>
          <FormItem v-if="key.by" class="data-sort-item" :label="`排序颜色 ${index + 1}`" :html-for="`${formId}-color-${index}`"><Select :id="`${formId}-color-${index}`" :value="key.by.color ?? 'none'" :aria-label="`排序颜色 ${index + 1}`" :disabled="controlsDisabled" :options="sortColorOptions(key)" @update:value="value => changeSortColor(key, value)" /></FormItem>
          <FormItem class="data-sort-item" :label="`排序方向 ${index + 1}`" :html-for="`${formId}-direction-${index}`"><Select :id="`${formId}-direction-${index}`" v-model:value="key.direction" :aria-label="`排序方向 ${index + 1}`" :disabled="controlsDisabled" :options="key.by ? sortColorDirections : sortValueDirections" /></FormItem>
          <Button :aria-label="`移除排序条件 ${index + 1}`" :disabled="controlsDisabled || keys.length === 1" @click="keys.splice(index, 1)">移除</Button>
        </div>
        </div>
        <div class="data-actions"><Button :disabled="controlsDisabled || keys.length >= sortKeyLimit" @click="addSortKey">添加排序条件</Button><Button type="primary" :disabled="controlsDisabled" :loading="busy" @click="applySort()">应用排序</Button><Button v-if="busy" :disabled="composing" @click="controller?.abort()">取消排序</Button></div>
      </template>
      </template>
    </Form>
  </Modal>
  <Modal :open="!!columnConfirmation" title="拆分合并并移动表格列" :footer="null" :width="420" :keyboard="!composing" @cancel="!composing && (columnConfirmation = undefined)">
    <p>移动尾部需要拆分 {{ columnConfirmation?.merges }} 个跨越表格行带的合并单元格。拆分和表格列更改将一起执行，可通过一次撤销恢复。</p>
    <div class="data-actions"><Button :disabled="composing" @click="columnConfirmation = undefined">取消</Button><Button type="primary" :disabled="controlsDisabled" @click="confirmTableColumn">确认拆分并继续</Button></div>
  </Modal>
</template>

<style scoped>
.sheet-data-panel { display: grid; gap: 12px; min-width: 0; padding-top: 8px; }
.table-settings-block, .table-row-block, .table-filter-body { display: contents; }
.table-column-actions { display: grid; border-bottom: 1px solid var(--data-border); padding-block-end: 8px; }
.table-column-actions > :deep(.ant-btn) { height: 40px; justify-content: flex-start; gap: 12px; padding-inline: 16px; }
.table-column-actions > :deep(.ant-btn:enabled svg) { color: v-bind('token.colorPrimary'); }
.sheet-data-panel-anchored .table-filter-body { display: grid; align-content: start; gap: 8px; min-width: 0; height: 240px; overflow: auto; margin-block: 4px 8px; }
.sheet-data-panel-anchored .table-filter-body > :deep(.table-filter-colors) { height: 240px; }
.sheet-data-panel-anchored .table-quick-sort { gap: 0; margin-bottom: 4px; }
.sheet-data-panel-anchored .table-quick-sort > :deep(.ant-btn:first-child) { border-start-end-radius: 0; border-end-end-radius: 0; }
.sheet-data-panel-anchored .table-quick-sort > :deep(.ant-btn:nth-child(2)) { border-start-start-radius: 0; border-end-start-radius: 0; margin-inline-start: -1px; }
.sheet-data-panel-anchored { grid-template-columns: minmax(0, 1fr); gap: 8px; }
.table-filter-status, .sheet-data-panel-anchored .data-source-range, .sheet-data-panel-anchored .data-reload { order: 1; }
.sheet-data-panel-anchored .table-settings-block, .sheet-data-panel-anchored .table-row-block { display: grid; gap: 8px; min-width: 0; order: 1; }
.sheet-data-panel-anchored > :deep(.ant-form-item.ant-form-item) { grid-template-columns: minmax(0, 1fr); }
.sheet-data-panel :deep(.ant-form-item) { min-width: 0; margin-bottom: 0; }
:is(.sheet-data-panel, .sheet-data-panel:not(.sheet-data-panel-anchored) > .table-filter-body) > :deep(.ant-form-item) { display: grid; grid-template-columns: 115px minmax(0, 1fr); align-items: center; column-gap: 10px; }
:is(.sheet-data-panel, .sheet-data-panel:not(.sheet-data-panel-anchored) > .table-filter-body) > :deep(.ant-form-item .ant-form-item-row) { display: contents; }
:is(.sheet-data-panel, .sheet-data-panel:not(.sheet-data-panel-anchored) > .table-filter-body) > :deep(.ant-form-item .ant-form-item-label) { padding: 0; text-align: start; }
:is(.sheet-data-panel, .sheet-data-panel:not(.sheet-data-panel-anchored) > .table-filter-body) > :deep(.ant-form-item .ant-form-item-control) { min-width: 0; }
.data-actions { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
.table-confirm-actions > :first-child { margin-inline-end: auto; }
.table-quick-sort { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
.data-values { display: grid; gap: 6px; max-height: 220px; padding: 10px; overflow: auto; border: 1px solid var(--data-border); border-radius: 4px; }
.data-filter-member { display: flex; align-items: center; gap: 4px; min-height: 28px; min-width: 0; overflow-wrap: anywhere; }
.data-filter-member:hover { background: v-bind('token.colorFillAlter'); }
.data-filter-member .data-filter-only { margin-inline-start: auto; }
@media (hover: hover) {
  .data-filter-member:not(:hover):not(:focus-within) .data-filter-only { opacity: 0; pointer-events: none; }
}
.data-values.table-items { max-height: 180px; }
.table-member-name { overflow-wrap: anywhere; }
.data-color-swatch { display: inline-block; box-sizing: border-box; width: 14px; height: 14px; margin-inline-end: 6px; vertical-align: -2px; border: 1px solid var(--data-border); }
.data-value-tree { width: 100%; min-width: 0; border: 1px solid var(--data-border); border-radius: 4px; }
.data-value-count { color: v-bind('token.colorTextSecondary'); }
.sort-conditions { display: grid; gap: 8px; min-width: 0; }
.sort-grip { cursor: grab; touch-action: none; align-self: center; }
.sort-drop-before { box-shadow: 0 -2px v-bind('token.colorPrimary'); }
.sort-drop-after { box-shadow: 0 2px v-bind('token.colorPrimary'); }
.data-sort-key { display: grid; grid-template-columns: auto minmax(0, 1fr) 115px 95px auto; gap: 8px; }
.data-sort-key-color { grid-template-columns: auto minmax(0, 1fr) 115px minmax(92px, 1fr) 95px auto; }
.data-sort-item :deep(.ant-form-item-label) { position: absolute; width: 1px; height: 1px; overflow: hidden; white-space: nowrap; clip-path: inset(50%); }
.data-error { margin: 0; color: var(--data-error); }
.sheet-data-panel p { margin: 0; font-size: 12px; line-height: 1.6; }
@media (max-width: 600px) { :is(.sheet-data-panel, .sheet-data-panel:not(.sheet-data-panel-anchored) > .table-filter-body) > :deep(.ant-form-item) { grid-template-columns: 1fr; } .data-sort-key { grid-template-columns: 1fr 100px; } }
</style>

<style>
.ant-modal:has(.sheet-data-panel-anchored) .ant-modal-content { padding: 16px; border-radius: 10px; }
.ant-modal-wrap.sheet-table-filter-pass-through { pointer-events: none; }
.ant-modal-wrap.sheet-table-filter-pass-through .ant-modal { pointer-events: auto; }
</style>
