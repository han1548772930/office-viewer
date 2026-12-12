<script setup lang="ts">
import { Alert, Button, Checkbox, Form, FormItem, Input, Modal, Select, type InputRef } from 'antdv-next'
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard, workbookCommandParamsSignature } from '../../api/workbook-command-guards.ts'
import type { SheetRangeThemeStyle, SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { SHEET_TABLE_CONFIG_COMMAND, DELETE_SHEET_TABLE_COMMAND, type SheetTableConfigInput, type SheetTableConfigPublication } from '../../features/sheet-tables/sheet-table-config.ts'
import { SHEET_TABLE_THEME_COMMANDS } from '../../features/sheet-tables/sheet-table-theme.ts'
import SheetTableThemeFields from './SheetTableThemeFields.vue'
import SheetTableDesignFields from './SheetTableDesignFields.vue'
import SheetTableRowDialog from './SheetTableRowDialog.vue'
import { sheetTableDesignPrimary, type SheetTableDesignChanges } from '../../features/sheet-tables/sheet-table-design.ts'
import { useSheetTableDesignConfirmation } from './use-sheet-table-design-confirmation.ts'
import { sheetTableFilterButtonChanges, sheetTableResizeDraft } from '../../features/sheet-tables/sheet-table-settings-draft.ts'
import { formatProtectionRange } from '../../features/sheet-protection/range-protection.ts'
import { resolveVisibleSheetSelection } from '../../features/sheet-workbench/sheet-selection.ts'

type Mode = 'rename' | 'range' | 'theme' | 'settings' | 'delete'
const props = defineProps<{ studio: OfficeStudio; unitId: string; sheetId: string; table: SheetTableModel; revision: number; column: number;
  hostOpen: boolean; disabled: boolean; blocked: boolean; assertCurrent(revision?: number): void }>()
const emit = defineEmits<{ changed: [publication: SheetTableConfigPublication]; completed: []; error: [message: string] }>()
const mode = ref<Mode>(), error = ref(''), composing = ref(false), name = ref(''), address = ref(''), theme = ref('')
const themeDefinition = ref<SheetRangeThemeStyle>(), removeTheme = ref(false)
const showHeader = ref(true), showFilter = ref(true), columnButtons = ref<Record<string, boolean>>({})
const editCalculated = ref(false), columnId = ref(''), formula = ref(''), array = ref(false), input = ref<InputRef>()
const design = ref<SheetTableDesignChanges>({})
const { pending: designPending, execute: executeDesign, confirm: confirmDesign, cancel: cancelDesign } = useSheetTableDesignConfirmation(message => { error.value = message })
const owner = shallowRef<{ model: WorkbookModel; studio: OfficeStudio; unitId: string; sheetId: string; tableId: string; revision: number; history: number;
  userId: string; selection: ReturnType<OfficeStudio['getSelectionState']>; generation: number }>()
let generation = 0, stopped = false
const titles: Record<Mode, string> = { rename: '重命名表格', range: '调整表格范围', theme: '表格样式', settings: '表格设置', delete: '删除表格定义' }
const title = computed(() => mode.value ? titles[mode.value] : '')
const controlsDisabled = computed(() => !props.hostOpen || props.disabled || props.blocked || composing.value || !!designPending.value)
const workbook = computed(() => {
  props.revision
  return props.studio.getWorkbookModel(props.unitId)
})
const resizeDraft = computed(() => mode.value === 'range' && !composing.value && owner.value
  ? sheetTableResizeDraft(owner.value.model, props.table, address.value) : undefined)
watch([name, address], () => { if (mode.value === 'range' || mode.value === 'rename') error.value = '' }, { flush: 'sync' })
const columns = computed(() => props.table.columns.map(column => ({ label: column.name, value: column.id })))
watch([() => props.studio, () => props.unitId, () => props.sheetId, () => props.table.id, () => props.revision, () => props.hostOpen], () => {
  const captured = owner.value
  if (captured && props.hostOpen && captured.studio === props.studio && captured.unitId === props.unitId && captured.sheetId === props.sheetId
    && captured.tableId === props.table.id && captured.revision === props.revision && captured.model === props.studio.getWorkbookModel(props.unitId)
    && captured.history === props.studio.editor.history.captureSavepoint(props.unitId).generation) return
  generation++; mode.value = undefined; owner.value = undefined; composing.value = false; cancelDesign()
})
watch(() => props.studio, (studio, _previous, cleanup) => {
  const subscription = studio.events.addEvent('FormulaCalculationResultApplied', event => {
    const captured = owner.value
    if (!captured || captured.studio !== studio || event.unitId !== captured.unitId || event.baseRevision !== captured.revision
      || event.historyGeneration !== captured.history || !props.hostOpen || !mode.value || studio.isDisposed
      || event.modelRevision !== studio.getWorkbookRevision(captured.unitId)
      || workbookCommandParamsSignature(studio.getSelectionState(captured.unitId, captured.sheetId)) !== workbookCommandParamsSignature(captured.selection)) return
    const model = studio.getWorkbookModel(captured.unitId)
    if (model?.activeSheetId !== captured.sheetId || studio.currentUserId !== captured.userId || studio.activeWorkbookId !== captured.unitId) return
    captured.model = model; captured.revision = event.modelRevision
  })
  cleanup(() => subscription.dispose())
}, { immediate: true })
watch(columnId, id => { const column = props.table.columns.find(column => column.id === id); formula.value = column?.formula ?? ''; array.value = column?.formulaIsArray === true })
onBeforeUnmount(() => { stopped = true; generation++; owner.value = undefined })
function open(value: Mode): void {
  if (controlsDisabled.value) return
  try {
    props.assertCurrent(props.revision)
    const model = props.studio.getWorkbookModel(props.unitId)
    if (!model) throw new Error('表格工作簿已关闭。')
    owner.value = { model, studio: props.studio, unitId: props.unitId, sheetId: props.sheetId, tableId: props.table.id, revision: props.revision,
      history: props.studio.editor.history.captureSavepoint(props.unitId).generation, userId: props.studio.currentUserId,
      selection: props.studio.getSelectionState(props.unitId, props.sheetId), generation }
    name.value = props.table.name; address.value = formatProtectionRange(props.table.range); theme.value = props.table.styleName
    themeDefinition.value = undefined; removeTheme.value = false
    showHeader.value = props.table.showHeaderRow; showFilter.value = props.table.showAutoFilter !== false
    design.value = { showTotalsRow: props.table.showTotalsRow,
      ...(props.table.showFirstColumn === undefined ? {} : { showFirstColumn: props.table.showFirstColumn }),
      ...(props.table.showLastColumn === undefined ? {} : { showLastColumn: props.table.showLastColumn }),
      ...(props.table.showRowStripes === undefined ? {} : { showRowStripes: props.table.showRowStripes }),
      ...(props.table.showColumnStripes === undefined ? {} : { showColumnStripes: props.table.showColumnStripes }) }
    columnButtons.value = Object.fromEntries(props.table.columns.map(column => [column.id, column.showFilterButton !== false]))
    columnId.value = props.table.columns[props.column - props.table.range.startCol]?.id ?? props.table.columns[0]?.id ?? ''
    const column = props.table.columns.find(column => column.id === columnId.value)
    formula.value = column?.formula ?? ''; array.value = column?.formulaIsArray === true; editCalculated.value = false
    mode.value = value; error.value = ''
    const captured = owner.value
    void nextTick(() => { if (!stopped && owner.value === captured && mode.value === value && (value === 'rename' || value === 'range')) input.value?.focus() })
  } catch (failure) { emit('error', failure instanceof Error ? failure.message : String(failure)) }
}
function close(): void { if (!composing.value) { cancelDesign(); mode.value = undefined; owner.value = undefined; error.value = '' } }
function designInputData() {
  const filterButtons = sheetTableFilterButtonChanges(props.table, showFilter.value, columnButtons.value)
  return { ...design.value, settings: {
    ...(showHeader.value === props.table.showHeaderRow ? {} : { options: { showHeader: showHeader.value } }),
    ...(filterButtons ? { filterButtons } : {}),
    ...(editCalculated.value ? { calculatedColumn: { columnId: columnId.value, formula: formula.value, formulaIsArray: array.value } } : {}) } }
}
function enter(event: KeyboardEvent): void {
  if (event.key !== 'Enter' || (mode.value !== 'range' && mode.value !== 'rename')) return
  event.stopPropagation()
  if (composing.value || event.isComposing || event.keyCode === 229) return
  event.preventDefault()
  if (!event.repeat) submit()
}
function submit(): void {
  const captured = owner.value, action = mode.value
  if (!captured || !action || controlsDisabled.value) return
  try {
    const designSignature = action === 'settings' ? workbookCommandParamsSignature(designInputData()) : undefined
    const { studio, unitId, sheetId, tableId, revision, history, userId } = captured
    const sameHost = () => !stopped && generation === captured.generation && props.studio === studio && props.unitId === unitId && props.sheetId === sheetId
      && props.hostOpen && owner.value === captured && mode.value === action && props.table.id === tableId && studio.currentUserId === userId && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
      && studio.getWorkbookModel(unitId)?.activeSheetId === sheetId && studio.editor.history.captureSavepoint(unitId).generation === history
    const current = () => {
      if (!sameHost() || props.disabled || props.blocked || composing.value || studio.getWorkbookModel(unitId) !== captured.model || studio.getWorkbookRevision(unitId) !== revision
        || action === 'settings' && workbookCommandParamsSignature(designInputData()) !== designSignature
        || workbookCommandParamsSignature(studio.getSelectionState(unitId, sheetId)) !== workbookCommandParamsSignature(captured.selection)) throw new Error('表格、选区或内容版本已更改，请重新打开设置。')
      props.assertCurrent(revision)
    }
    current()
    const target = { unitId, sheetId, tableId, expectedRevision: revision, expectedHistoryGeneration: history, expectedUserId: userId, host: 'workbench' as const }
    const config: Partial<SheetTableConfigInput> = {}
    if (action === 'rename') {
      const next = name.value.trim()
      if (next === props.table.name) { close(); return }
      config.name = next
    }
    if (action === 'range') {
      const draft = sheetTableResizeDraft(captured.model, props.table, address.value)
      if (!draft.range) throw new RangeError(draft.error)
      config.updateRange = { newRange: draft.range }
    }
    if (action === 'theme') config.theme = theme.value
    const closeCaptured = () => { if (owner.value === captured && mode.value === action) close() }
    const completed = () => { if (sameHost()) emit('completed'); closeCaptured() }
    const complete = (changed: boolean): void => {
      if (!changed) { closeCaptured(); return }
      if (!sameHost() || studio.getWorkbookRevision(unitId) !== revision + 1) { completed(); return }
      const model = studio.getWorkbookModel(unitId), table = model?.tables?.find(table => table.id === tableId && table.sheetId === sheetId), sheet = model?.sheets.find(sheet => sheet.id === sheetId)
      const selected = studio.getSelectionState(unitId, sheetId)
      if (!model || !sheet || !captured.selection?.primary || !selected?.primary || action !== 'delete' && !table) { completed(); return }
      let old = captured.selection
      const beforeTable = captured.model.tables?.find(item => item.id === tableId)
      if (action === 'settings' && beforeTable && table && old.ranges.length === 1 && old.primary) {
        const primary = sheetTableDesignPrimary(beforeTable, table, old.primary)
        if (primary.row !== old.primary.row || primary.column !== old.primary.column) old = { ranges: [{ unitId, sheetId,
          startRow: primary.row, endRow: primary.row, startColumn: primary.column, endColumn: primary.column, rangeType: 0 }], activeRangeIndex: 0, primary }
      }
      const primary = old.primary
      if (!primary) { completed(); return }
      const hidden = (model.tables ?? []).filter(table => table.sheetId === sheetId).flatMap(table => table.autoFilter?.filteredRows ?? [])
      const expected = resolveVisibleSheetSelection({ ranges: old.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
        startCol: range.startColumn, endCol: range.endColumn, rangeType: range.rangeType })), activeRangeIndex: old.activeRangeIndex,
        primary: { ...primary } }, { ...sheet, rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384, filteredRows: sheet.autoFilter?.filteredRows }, hidden)
      if (expected.primary?.row !== selected.primary.row || expected.primary.column !== selected.primary.column) { completed(); return }
      emit('changed', { ...target, baseRevision: revision, revision: revision + 1, historyGeneration: history, userId,
        range: { ...(table?.range ?? props.table.range) }, columnIds: table?.columns.map(column => column.id) ?? [], primary: { ...selected.primary },
        ...(action === 'delete' ? { removed: true as const } : {}) })
      closeCaptured()
    }
    if (action === 'settings') { executeDesign(studio, { ...designInputData(), ...target }, current, complete); return }
    const themeCommand = action === 'theme' && (removeTheme.value || themeDefinition.value)
    const changed = studio.executeCommandSync(action === 'delete' ? DELETE_SHEET_TABLE_COMMAND
      : themeCommand ? removeTheme.value ? SHEET_TABLE_THEME_COMMANDS.remove : SHEET_TABLE_THEME_COMMANDS.add : SHEET_TABLE_CONFIG_COMMAND,
      bindWorkbookCommandGuard({ ...(themeCommand ? removeTheme.value ? { themeName: theme.value } : { themeStyleJson: themeDefinition.value } : config), ...target }, current))
    complete(changed === true)
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}
</script>
<template>
  <div class="table-config-actions"><Button :disabled="controlsDisabled" @click="open('rename')">重命名表格</Button><Button :disabled="controlsDisabled" @click="open('range')">调整表格范围</Button><Button :disabled="controlsDisabled" @click="open('theme')">表格样式</Button><Button :disabled="controlsDisabled" @click="open('settings')">表格设置</Button><Button danger :disabled="controlsDisabled" @click="open('delete')">删除表格定义</Button></div>
  <Modal :open="!!mode" :title="title" :footer="null" :width="520" :keyboard="!composing && !designPending" @cancel="close">
    <Form layout="vertical" :disabled="disabled || blocked || !!designPending" @submit.prevent @keydown.capture="enter" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem v-if="mode === 'rename'" label="表格名称"><Input ref="input" v-model:value="name" :maxlength="255" aria-label="表格名称" placeholder="输入表格名称" /></FormItem>
      <FormItem v-if="mode === 'range'" label="新表格范围"><Input ref="input" v-model:value="address" aria-label="新表格范围" placeholder="A1:D20" /></FormItem>
      <SheetTableThemeFields v-if="mode === 'theme' && workbook" :workbook="workbook" :theme="theme" :definition="themeDefinition" :remove="removeTheme" :disabled="controlsDisabled"
        @change="theme = $event.theme; themeDefinition = $event.definition; removeTheme = $event.remove" @error="error = $event" />
      <template v-if="mode === 'settings'">
        <FormItem :label="null"><Checkbox v-model:checked="showHeader">显示表格标题行</Checkbox></FormItem>
        <SheetTableDesignFields v-model="design" :table="table" :active-column-id="columnId" :disabled="disabled || blocked || !!designPending" />
        <FormItem :label="null"><Checkbox v-model:checked="showFilter">显示表格筛选按钮</Checkbox></FormItem>
        <p>隐藏按钮会保留已有筛选条件。</p>
        <FormItem label="各字段筛选按钮"><div class="table-column-buttons"><Checkbox v-for="column in table.columns" :key="column.id" v-model:checked="columnButtons[column.id]" :disabled="disabled || blocked || !!designPending || !showFilter">{{ column.name }}</Checkbox></div></FormItem>
        <FormItem :label="null"><Checkbox v-model:checked="editCalculated">同时更新此字段计算列</Checkbox></FormItem>
        <template v-if="editCalculated"><FormItem label="配置计算列字段" name="table-calculated-column"><Select v-model:value="columnId" :options="columns" aria-label="配置计算列字段" /></FormItem><FormItem label="计算列公式"><Input.TextArea v-model:value="formula" :rows="2" :maxlength="32768" aria-label="配置计算列公式" /></FormItem><FormItem :label="null"><Checkbox v-model:checked="array">每行使用单格数组公式</Checkbox></FormItem><p>空公式会停止未来自动填充，保留现有单元格。</p></template>
      </template>
      <p v-if="mode === 'delete'">删除表格定义会保留单元格，移除表格筛选和样式；表格公式引用将失效。可通过一次撤销恢复。</p>
      <Alert v-if="error || resizeDraft?.error" type="error" :title="error || resizeDraft?.error" show-icon role="alert" />
      <div class="table-config-actions table-config-footer"><Button :disabled="composing" @click="close">取消</Button><Button type="primary" :danger="mode === 'delete'" :disabled="controlsDisabled || !!resizeDraft?.error" @click="submit">{{ mode === 'delete' ? '确认删除表格' : '应用表格配置' }}</Button></div>
    </Form>
  </Modal>
  <SheetTableRowDialog :open="!!designPending" title="拆分合并并更新表格设计" :count="designPending?.ranges.length ?? 0" :blocked="disabled || blocked || composing" @confirm="confirmDesign" @cancel="cancelDesign" />
</template>
<style scoped>
.table-config-actions { display: flex; flex-wrap: wrap; gap: 8px; }
.table-config-footer { justify-content: flex-end; margin-top: 16px; }
.table-column-buttons { display: grid; gap: 8px; max-height: 256px; overflow: auto; }
p { font-size: 12px; line-height: 1.6; }
</style>
