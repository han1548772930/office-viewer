<script setup lang="ts">
import { Alert, Button, Modal, Tabs, theme } from 'antdv-next'
import { Save } from 'lucide-vue-next'
import { computed, defineAsyncComponent, onUnmounted, ref, shallowRef } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import { FOffice } from '../../api/facade'
import { WORKBOOK_WINDOW_COMMANDS } from '../../api/workbook-native-protection-commands'
import { workbookWindows } from '../../features/sheet-protection/workbook-window-settings'
import { equivalentModelData } from '../../platform/commands/model-equivalence'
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
const tabs = computed(() => workbook.value?.sheets.filter(sheet => {
  if (sheet.visible === false) return false
  try { studio.assertCanViewWorksheet(unitId, sheet.id); return true }
  catch { return false }
}).map(sheet => ({ key: sheet.id, label: sheet.name })) ?? [])
const open = ref(true), error = ref('')
const editor = ref<{ save(): Promise<void> }>()
const canSaveView = computed(() => !studio.isReadOnly && !!workbook.value && workbook.value.nativeProtection?.flags.windows !== true)
const width = computed(() => Math.max(360, Math.min(1600, (source.value?.windowWidth || 21000) / 15)))
const height = computed(() => `min(78vh, ${Math.max(280, (source.value?.windowHeight || 12900) / 15)}px)`)
const permission = owner.events.addEvent('ContentReadPermissionChanged', event => {
  if (event.unitId !== unitId) return
  try { owner.assertContentReadAllowed(unitId) }
  catch { open.value = false }
})
onUnmounted(() => { permission.dispose(); studio.dispose() })

function keydown(event: KeyboardEvent): void {
  if (!(event.ctrlKey || event.metaKey) || event.altKey || event.isComposing || event.defaultPrevented || event.key.toLowerCase() !== 's') return
  event.preventDefault()
  if (canSaveView.value) void editor.value?.save()
}

function selectSheet(key: string | number): void {
  if (typeof key !== 'string') return
  try { FOffice.newAPI(studio).getWorkbook(unitId)?.setActiveSheet(key) }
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
    if (windows[index].activeSheetId === current.activeSheetId) return
    windows[index] = { ...windows[index], activeSheetId: current.activeSheetId }
    owner.executeCommandSync(WORKBOOK_WINDOW_COMMANDS.set, { unitId, windows,
      expectedRevision: owner.getWorkbookRevision(unitId), expectedUserId: owner.currentUserId,
      expectedHistoryGeneration: owner.editor.history.captureSavepoint(unitId).generation })
    const saved = owner.getWorkbookModel(unitId)
    if (saved) source.value = workbookWindows(saved)[index]
  } catch (reason) { error.value = reason instanceof Error ? reason.message : '次窗口设置保存失败。' }
}
</script>

<template>
  <Modal v-model:open="open" :title="`${workbook?.name ?? '工作簿'} · 窗口 ${index + 1}`" :width="width" centered :footer="null"
    :mask="false" :destroy-on-hidden="true" :focusable="{ focusTriggerAfterClose: false }" :after-close="() => emit('closed')">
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
