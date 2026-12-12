<script setup lang="ts">
import { Alert, Button, Dropdown } from 'antdv-next'
import { Menu as MenuIcon, Plus } from 'lucide-vue-next'
import { computed, inject, nextTick, onDeactivated, ref, shallowRef, watch } from 'vue'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import type { SheetTableModel } from '../../domain/model.ts'
import { sheetTableAnchors, sheetTableCanvasMenu, sheetTableInsertHandle, type SheetTableCanvasAction } from '../../features/sheet-tables/sheet-table-canvas-controls.ts'
import { sheetTableContextSelection, sheetTableSettingsTarget } from '../../features/sheet-tables/sheet-table-context-selection.ts'
import { SHEET_TABLE_ROW_COMMANDS } from '../../features/sheet-tables/sheet-table-rows.ts'
import { DELETE_SHEET_TABLE_COMMAND, SHEET_TABLE_CONFIG_COMMAND } from '../../features/sheet-tables/sheet-table-config.ts'
import { sheetTableControlHost } from './use-sheet-table-workbench.ts'
import SheetTableThemeSidebar from './SheetTableThemeSidebar.vue'
import SheetTableConfigFields from './SheetTableConfigFields.vue'

const props = defineProps<{ geometry: SpreadsheetGeometry; viewport: GridViewport; tables: readonly SheetTableModel[];
  unitId: string; sheetId: string; revision?: number; history?: number; userId: string; blocked: boolean }>()
const emit = defineEmits<{ command: [id: string, params: unknown] }>()
const host = inject(sheetTableControlHost, undefined)
const menu = ref(''), error = ref('')
const anchors = computed(() => host ? sheetTableAnchors(props.geometry, props.viewport, props.tables) : [])
const insert = shallowRef<ReturnType<typeof sheetTableInsertHandle>>()
const dialog = shallowRef<{ table: SheetTableModel; action: SheetTableCanvasAction; revision: number; history: number }>()
const studio = computed(() => host?.state().studio)
function ready(): boolean {
  const state = host?.state(), current = state?.studio
  return !!state && !!current && !current.isDisposed && !current.isReadOnly && state.active && !state.blocked && !props.blocked
    && state.unitId === props.unitId && state.sheetId === props.sheetId && state.userId === props.userId && current.currentUserId === props.userId
    && current.activeWorkbookId === props.unitId && current.editor.state.activeKind === 'workbook'
    && current.getWorkbookModel(props.unitId)?.activeSheetId === props.sheetId
}
function reset() { menu.value = ''; insert.value = undefined }
function clear() { reset(); dialog.value = undefined; error.value = '' }
onDeactivated(clear)
watch([() => props.unitId, () => props.sheetId, () => props.userId, () => props.history, studio, () => host?.state().active], clear, { flush: 'sync' })
watch([() => props.viewport.width, () => props.viewport.height, () => props.viewport.scrollTop, () => props.viewport.scrollLeft, () => props.viewport.zoom, () => props.revision,
  () => props.blocked, () => props.geometry], reset, { flush: 'sync' })
watch(() => props.revision, () => { if (dialog.value && !props.tables.some(item => item.id === dialog.value?.table.id)) clear() })
function hover(x: number, y: number) {
  if (!host || props.blocked || dialog.value || menu.value || !ready()) { insert.value = undefined; return }
  const next = sheetTableInsertHandle(props.geometry, props.viewport, props.tables, x, y)
  if (next?.tableId !== insert.value?.tableId || next?.index !== insert.value?.index) {
    insert.value = next && !studio.value?.getCommandDisabledReasons(SHEET_TABLE_ROW_COMMANDS.insert, props.unitId).length ? next : undefined
  }
}
function leave() { insert.value = undefined }
defineExpose({ hover, leave, openSettings })
function openSettings(params: unknown): boolean {
  const current = studio.value, { unitId, sheetId, userId } = props
  if (!current || !ready() || dialog.value || host?.resizing() || current.getCommandDisabledReasons(SHEET_TABLE_CONFIG_COMMAND, unitId).length) return false
  const revision = current.getWorkbookRevision(unitId), history = current.editor.history.captureSavepoint(unitId).generation
  const tableId = sheetTableSettingsTarget(params, { unitId, sheetId, userId, revision, history })
  if (!tableId || props.revision !== revision || props.history !== history || !props.tables.some(table => table.id === tableId)) return false
  const table = current.getWorkbookModel(unitId)?.tables?.find(item => item.id === tableId && item.sheetId === sheetId)
  if (!table || !sheetTableContextSelection(table.range, current.getSelectionState(unitId, sheetId)?.ranges ?? [])) return false
  reset(); error.value = ''
  dialog.value = { table, action: 'settings', revision, history }
  return true
}
function addRow() {
  const target = insert.value
  reset()
  if (!target || !ready() || !props.tables.some(table => table.id === target.tableId)
    || studio.value?.getCommandDisabledReasons(SHEET_TABLE_ROW_COMMANDS.insert, props.unitId).length) return
  emit('command', SHEET_TABLE_ROW_COMMANDS.insert, { unitId: props.unitId, sheetId: props.sheetId, tableId: target.tableId,
    index: target.index, count: 1, host: 'workbench', expectedRevision: props.revision, expectedHistoryGeneration: props.history, expectedUserId: props.userId })
}
function changeMenu(id: string, open: boolean) {
  if (open && ready() && !dialog.value) { leave(); menu.value = id }
  else if (menu.value === id) menu.value = ''
}
function itemsFor(table: SheetTableModel) {
  return { items: sheetTableCanvasMenu.map(item => ({ ...item, disabled: !!studio.value?.getCommandDisabledReasons(
    item.key === 'delete' ? DELETE_SHEET_TABLE_COMMAND : SHEET_TABLE_CONFIG_COMMAND, props.unitId).length })),
  onClick: ({ key }: { key: string | number }) => {
    const action = sheetTableCanvasMenu.find(item => item.key === key)?.key, current = studio.value
    reset()
    if (!action || !current || !ready() || !props.tables.some(item => item.id === table.id)) return
    const model = current.getWorkbookModel(props.unitId), target = model?.tables?.find(item => item.id === table.id && item.sheetId === props.sheetId)
    const revision = current.getWorkbookRevision(props.unitId), history = current.editor.history.captureSavepoint(props.unitId).generation
    if (!target || props.revision !== undefined && revision !== props.revision || props.history !== undefined && history !== props.history) return
    error.value = ''
    if (action === 'delete') {
      const { unitId, sheetId, userId } = props
      const guard = () => {
        if (!ready() || studio.value !== current || current.getWorkbookModel(unitId) !== model || current.currentUserId !== userId
          || current.getWorkbookRevision(unitId) !== revision || current.editor.history.captureSavepoint(unitId).generation !== history
          || !props.tables.some(item => item.id === table.id) || current.getCommandDisabledReasons(DELETE_SHEET_TABLE_COMMAND, unitId).length) {
          throw new Error('表格或权限已变化，请重新打开表格菜单。')
        }
      }
      try {
        guard()
        const changed = current.executeCommandSync(DELETE_SHEET_TABLE_COMMAND, bindWorkbookCommandGuard({
          unitId, sheetId, tableId: table.id, host: 'workbench' as const, expectedUserId: userId,
          expectedRevision: revision, expectedHistoryGeneration: history,
        }, guard))
        if (!changed) { error.value = '删除表格失败，请重新打开表格菜单。'; return }
        if (ready() && current === studio.value && props.unitId === unitId && props.sheetId === sheetId && props.userId === userId
          && current.getWorkbookRevision(unitId) === revision + 1) {
          host?.refresh(current, unitId)
          restoreFocus()
        }
      } catch (cause) { error.value = cause instanceof Error ? cause.message : String(cause) }
      return
    }
    if (action === 'range') {
      if (!host?.openResize(table.id)) error.value = '当前无法调整表格范围，请重新打开表格菜单。'
      return
    }
    dialog.value = { table: target, action, revision, history }
  } }
}
function assertCurrent(revision?: number) {
  const current = studio.value, request = dialog.value
  if (!request || !current || !ready() || current.getWorkbookRevision(props.unitId) !== (revision ?? request.revision)
    || current.editor.history.captureSavepoint(props.unitId).generation !== request.history
    || !props.tables.some(item => item.id === request.table.id)) throw new Error('表格或工作表已改变，请重新打开表格菜单。')
}
function calculated(table: SheetTableModel, revision: number) {
  const request = dialog.value, current = studio.value
  if (!request || request.action !== 'settings' || request.table.id !== table.id || table.sheetId !== props.sheetId || !current) return
  if (!ready() || current.getWorkbookRevision(props.unitId) !== revision
    || current.editor.history.captureSavepoint(props.unitId).generation !== request.history) { clear(); return }
  dialog.value = { ...request, table, revision }
  host?.refresh(current, props.unitId)
}
function close(refresh = false) {
  if (!dialog.value) return
  const current = studio.value, unit = props.unitId
  dialog.value = undefined
  if (refresh && current && ready()) host?.refresh(current, unit)
  restoreFocus()
}
function restoreFocus() {
  const current = studio.value, unit = props.unitId, sheet = props.sheetId
  void nextTick(() => {
    if (!dialog.value && !menu.value && current === studio.value && props.unitId === unit && props.sheetId === sheet
      && host?.canRestoreFocus() && ready()) host.focus()
  })
}
</script>
<template>
  <Dropdown v-for="anchor in anchors" :key="anchor.table.id" :trigger="['click']" placement="bottomLeft" :open="menu === anchor.table.id"
    :menu="itemsFor(anchor.table)" :classes="{ root: 'office-command-menu' }" destroy-on-hidden @update:open="changeMenu(anchor.table.id, $event)">
    <Button type="text" class="sheet-table-anchor" :data-table-anchor="anchor.table.id" :aria-label="`表格菜单 ${anchor.table.name}`"
      :aria-expanded="menu === anchor.table.id" :disabled="blocked || !!dialog" :style="{ left: `${anchor.left}px`, top: `${anchor.top}px`, width: `${anchor.width}px`,
        transform: `scale(${viewport.zoom})`, clipPath: anchor.clipPath, color: anchor.text, backgroundColor: anchor.fill }"
      @pointerdown.stop @pointermove.stop="leave" @dblclick.stop @contextmenu.prevent.stop @keydown.stop>
      <span class="table-display-name">{{ anchor.table.name }}</span><span class="table-menu-toggle"><MenuIcon :size="16" aria-hidden="true" /></span>
    </Button>
  </Dropdown>
  <Button v-if="insert" type="text" class="sheet-table-add-row" :data-table-insert-row="insert.index" aria-label="在下方插入表格行"
    :style="{ left: `${insert.left}px`, top: `${insert.top}px`, width: `${insert.size}px`, height: `${insert.size}px`, clipPath: insert.clipPath, '--table-button-fill': insert.fill }"
    @pointerdown.stop.prevent @pointermove.stop @click.stop="addRow" @dblclick.stop @contextmenu.prevent.stop @keydown.stop>
    <Plus :size="8 * viewport.zoom" aria-hidden="true" />
  </Button>
  <SheetTableThemeSidebar v-if="dialog?.action === 'theme' && studio" :unit-id="unitId" :sheet-id="sheetId" :table-id="dialog.table.id"
    :revision="revision" :blocked="blocked" @close="close()" />
  <SheetTableConfigFields v-else-if="dialog && studio" :studio="studio" :unit-id="unitId" :sheet-id="sheetId" :table="dialog.table"
    :revision="revision ?? dialog.revision" :column="dialog.table.range.startCol" :standalone-action="dialog.action" :host-open="true"
    :blocked="blocked" :disabled="!ready()" :assert-current="assertCurrent" @calculated="calculated" @changed="close(true)" @completed="close(true)" @closed="close()"
    @error="message => { error = message; close() }" />
  <Alert v-if="error" class="table-control-error" type="error" show-icon closable :title="error" @close="error = ''" />
</template>
<style scoped>
.sheet-table-anchor.ant-btn { position: absolute; z-index: 3; transform-origin: top left; display: flex; height: 28px; padding: 0 0 0 12px; gap: 0;
  border-radius: 14px 14px 0 0; border: 1px solid rgb(0 0 0 / 22%); font-size: 13px; font-weight: 600; overflow: hidden; }
.table-display-name { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; text-align: left; }
.table-menu-toggle { width: 30px; height: 100%; display: grid; place-items: center; position: relative; }
.table-menu-toggle::before { content: ''; position: absolute; inset: 5px auto 5px 0; border-left: 1px solid rgb(0 0 0 / 20%); }
.table-menu-toggle:hover, .sheet-table-anchor[aria-expanded=true] .table-menu-toggle { background: rgb(0 0 0 / 12%); }
.sheet-table-add-row.ant-btn { position: absolute; z-index: 4; min-width: 0; padding: 0; border: none; background: transparent; color: var(--table-button-fill); }
.sheet-table-add-row::before { content: ''; position: absolute; inset: 9.09%; border-radius: 50%; background: #fff; border: 1px solid var(--table-button-fill); }
.sheet-table-add-row :deep(svg) { position: relative; }
.table-control-error { position: absolute; top: 0; right: 0; z-index: 5; }
</style>
