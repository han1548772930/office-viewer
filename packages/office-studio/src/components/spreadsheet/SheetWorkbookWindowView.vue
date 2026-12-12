<script setup lang="ts">
import { Alert, Button, Modal, Tabs, theme } from 'antdv-next'
import { Save } from 'lucide-vue-next'
import { computed, defineAsyncComponent, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import { SHEET_ACTIVATION_COMMAND_IDS } from '../../api/sheet-activation-commands'
import { WORKBOOK_WINDOW_COMMANDS } from '../../api/workbook-native-protection-commands'
import type { NativeWindowSheetView } from '../../domain/workbook-views'
import { CHART_SHEET_METADATA_KEY, readChartSheet } from '../../features/charts/chart-sheet-model'
import { workbookWindows } from '../../features/sheet-protection/workbook-window-settings'
import { readWindowSheetView } from '../../parser/workbook-window-source'
import { equivalentModelData } from '../../platform/commands/model-equivalence'
import { changedWindowSheetView, windowSelection } from '../../features/sheet-protection/workbook-window-view.ts'
import { cellAddress } from '../../rendering/spreadsheet/layout'
import { toExcelWorkbookView } from '../../services/excelViewAdapter'

const props = defineProps<{ studio: OfficeStudio; unitId: string; index: number }>()
const emit = defineEmits<{ closed: [] }>()
const ExcelWorkbench = defineAsyncComponent(() => import('../ExcelWorkbench.vue'))
const { token } = theme.useToken()
const owner = props.studio, unitId = props.unitId, index = props.index
const opened = owner.getWorkbookModel(unitId)
const source = shallowRef(opened && workbookWindows(opened)[index])
const studio = owner.createWorkbenchContext(unitId, {
  readOnly: () => owner.isReadOnly,
  workbookWindow: { activeSheetId: source.value?.activeSheetId },
})
const workbook = computed(() => studio.getWorkbookModel(unitId))
const view = computed(() => workbook.value && toExcelWorkbookView(workbook.value))
const open = ref(true), error = ref('')
const editor = ref<{ save(): Promise<void>; activateSheet(sheetId: string): boolean }>()
const tabSwitchDisabled = computed(() => !open.value || !editor.value || studio.isDisposed
  || SHEET_ACTIVATION_COMMAND_IDS.some(id => studio.getCommandDisabledReasons(id, unitId).length > 0))
const tabs = computed(() => workbook.value?.sheets.filter(sheet => {
  if (sheet.visible === false) return false
  try { studio.assertCanViewWorksheet(unitId, sheet.id); return true }
  catch { return false }
}).map(sheet => ({ key: sheet.id, label: sheet.name, disabled: tabSwitchDisabled.value })) ?? [])
const canSaveView = computed(() => !studio.isReadOnly && !!workbook.value && workbook.value.nativeProtection?.flags.windows !== true)
const width = computed(() => Math.max(360, Math.min(1600, (source.value?.windowWidth || 21000) / 15)))
const height = computed(() => `min(78vh, ${Math.max(280, (source.value?.windowHeight || 12900) / 15)}px)`)
const permission = owner.events.addEvent('ContentReadPermissionChanged', event => {
  if (event.unitId !== unitId) return
  try { owner.assertContentReadAllowed(unitId) }
  catch { open.value = false }
})
onUnmounted(() => { permission.dispose(); studio.dispose() })

const visited = new Map<string, NativeWindowSheetView>()
function captureSheetView(sheetId: string): NativeWindowSheetView {
  const sheet = workbook.value?.sheets.find(candidate => candidate.id === sheetId)
  const fit = studio.getWorksheetZoomToFit(unitId, sheetId)
  const zoomPercent = Math.max(10, Math.min(400, Math.round(studio.getWorksheetZoomRatio(unitId, sheetId) * 100)))
  if (sheet && readChartSheet(sheet)) return { sheetId, zoomPercent, zoomToFit: fit }
  const state = studio.getSelectionState(unitId, sheetId)
  const primary = state?.primary
  const ranges = state?.ranges.map(range => {
    const start = cellAddress(range.startRow, range.startColumn), end = cellAddress(range.endRow, range.endColumn)
    return start === end ? start : `${start}:${end}`
  })
  return { sheetId, zoomPercent, ...(primary && { activeCell: cellAddress(primary.row, primary.column) }),
    ...(ranges?.length && { ranges }) }
}

function restoreSheetView(sheetId: string): void {
  const sheet = workbook.value?.sheets.find(candidate => candidate.id === sheetId)
  if (!sheet || !source.value || visited.has(sheetId)) return
  const chart = sheet.metadata?.[CHART_SHEET_METADATA_KEY]
  const xml = sheet.metadata?.nativeSheetViews ?? (chart && typeof chart === 'object' && 'nativeViews' in chart ? chart.nativeViews : undefined)
  const native = readWindowSheetView(source.value, sheetId, xml)
  if (native?.zoomPercent !== undefined) studio.setWorksheetZoomRatio(unitId, sheetId, native.zoomPercent / 100, native.zoomToFit)
  const selection = native && !readChartSheet(sheet) && windowSelection(native)
  if (selection) {
    try {
      for (const range of selection.ranges) studio.assertCanViewRange(unitId, sheetId, {
        startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
      })
      studio.setSelections(unitId, sheetId, selection.ranges, selection.options)
    } catch { /* Keep the currently allowed selection. */ }
  }
  visited.set(sheetId, captureSheetView(sheetId))
}

watch(() => workbook.value?.activeSheetId, sheetId => {
  if (!sheetId || !open.value || studio.isDisposed) return
  try { restoreSheetView(sheetId) }
  catch (reason) { error.value = reason instanceof Error ? reason.message : '恢复工作表视图失败。' }
}, { immediate: true })

function keydown(event: KeyboardEvent): void {
  if (!(event.ctrlKey || event.metaKey) || event.altKey || event.isComposing || event.defaultPrevented || event.key.toLowerCase() !== 's') return
  event.preventDefault()
  if (canSaveView.value) void editor.value?.save()
}

function selectSheet(key: string | number): void {
  if (typeof key !== 'string' || tabSwitchDisabled.value) return
  error.value = ''
  try { editor.value?.activateSheet(key) }
  catch (reason) { error.value = reason instanceof Error ? reason.message : '切换工作表失败。' }
}

function saveView(): void {
  error.value = ''
  const parent = owner.getWorkbookModel(unitId), current = workbook.value
  if (!parent || !current || !canSaveView.value) return
  try {
    const windows = workbookWindows(parent)
    if (!windows[index] || !equivalentModelData(windows[index], source.value))
      throw new Error('次窗口设置已变化，请重新打开。')
    const views = new Map(windows[index].sheetViews?.map(view => [view.sheetId, view]))
    for (const [sheetId, initial] of visited) {
      if (!tabs.value.some(tab => tab.key === sheetId)) continue
      const view = captureSheetView(sheetId)
      if (!equivalentModelData(initial, view)) views.set(sheetId, changedWindowSheetView(views.get(sheetId), initial, view))
    }
    if (windows[index].activeSheetId === current.activeSheetId && equivalentModelData(windows[index].sheetViews ?? [], [...views.values()])) return
    windows[index] = { ...windows[index], activeSheetId: current.activeSheetId, ...(views.size && { sheetViews: [...views.values()] }) }
    const committed = owner.executeCommandSync(WORKBOOK_WINDOW_COMMANDS.set, { unitId, windows,
      expectedRevision: owner.getWorkbookRevision(unitId), expectedUserId: owner.currentUserId,
      expectedHistoryGeneration: owner.editor.history.captureSavepoint(unitId).generation })
    if (!committed) throw new Error('次窗口设置尚未保存。')
    const saved = owner.getWorkbookModel(unitId)
    if (saved) source.value = workbookWindows(saved)[index]
    for (const sheetId of visited.keys()) {
      if (tabs.value.some(tab => tab.key === sheetId)) visited.set(sheetId, captureSheetView(sheetId))
      else visited.delete(sheetId)
    }
  } catch (reason) { error.value = reason instanceof Error ? reason.message : '次窗口设置保存失败。' }
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" v-model:open="open" :title="`${workbook?.name ?? '工作簿'} · 窗口 ${index + 1}`" :width="width" centered :footer="null"
    :mask="false" :destroy-on-hidden="true" :focusable="{ focusTriggerAfterClose: false }" >
    <div class="sheet-workbook-window" :class="{ 'hide-horizontal-scroll': source?.showHorizontalScroll === false, 'hide-vertical-scroll': source?.showVerticalScroll === false }"
      :style="{ background: token.colorBgContainer, height }" data-office-embedding-boundary data-sheet-workbook-window @keydown.stop="keydown">
      <div class="sheet-workbook-window-actions">
        <Button size="small" :disabled="!canSaveView || !editor" @click="editor?.save()">
          <template #icon><Save :size="14" /></template>保存窗口设置
        </Button>
      </div>
      <Alert v-if="error" type="error" show-icon :message="error" />
      <ExcelWorkbench v-if="workbook && view" ref="editor" :studio="studio" :model-value="view" :studio-workbook-model="workbook"
        :can-undo="studio.editor.canUndo" :can-redo="studio.editor.canRedo" :window-view="true"
        @update:model-value="studio.editor.replaceWorkbookFromView($event, studio.regionalSettings.region.value)"
        @save="saveView" @undo="studio.undo('workbook', unitId)" @redo="studio.redo('workbook', unitId)" @notify="error = $event.message" />
      <Tabs v-if="source?.showSheetTabs !== false && tabs.length" size="small" :active-key="workbook?.activeSheetId" :items="tabs"
        class="sheet-workbook-window-tabs" aria-label="窗口工作表" @change="selectSheet" />
    </div>
  </Modal>
</template>

<style scoped>
.sheet-workbook-window { display: flex; flex-direction: column; overflow: hidden; }
.sheet-workbook-window-actions { flex: none; display: flex; justify-content: flex-end; padding-bottom: 6px; }
.sheet-workbook-window :deep(.excel-workbench) { flex: 1; min-height: 0; }
.sheet-workbook-window-tabs :deep(.ant-tabs-nav) { margin-bottom: 0; }
.hide-horizontal-scroll :deep(.canvas-scroll) { overflow-x: hidden; }
.hide-vertical-scroll :deep(.canvas-scroll) { overflow-y: hidden; }
</style>
