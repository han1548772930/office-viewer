<script setup lang="ts">
import { Alert, Drawer, Form } from 'antdv-next'
import { computed, inject, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import type { SheetRangeThemeStyle } from '../../domain/model.ts'
import { SHEET_TABLE_CONFIG_COMMAND } from '../../features/sheet-tables/sheet-table-config.ts'
import { SHEET_TABLE_THEME_COMMANDS } from '../../features/sheet-tables/sheet-table-theme.ts'
import { sheetTableControlHost } from './use-sheet-table-workbench.ts'
import SheetTableThemeFields from './SheetTableThemeFields.vue'

const props = defineProps<{ unitId: string; sheetId: string; tableId: string; revision?: number; blocked: boolean }>()
const emit = defineEmits<{ close: [] }>()
const host = inject(sheetTableControlHost, undefined)
const { unitId, sheetId, tableId } = props
const studio = host?.state().studio, userId = studio?.currentUserId
const workbook = shallowRef(studio?.getWorkbookModel(unitId))
const table = computed(() => workbook.value?.tables?.find(item => item.sheetId === sheetId && item.id === tableId))
const error = ref(''), busy = ref(false)
let disposed = false
onBeforeUnmount(() => { disposed = true })
watch(() => props.revision, () => {
  if (!studio || studio.isDisposed || disposed) return
  workbook.value = studio.getWorkbookModel(unitId)
  if (!table.value) emit('close')
})
function change(value: { theme: string; definition?: SheetRangeThemeStyle; remove: boolean }) {
  if (!studio || props.blocked || busy.value || disposed || !table.value || studio.isDisposed) return
  const current = studio, model = workbook.value
  const revision = current.getWorkbookRevision(unitId), history = current.editor.history.captureSavepoint(unitId).generation
  const command = value.remove ? SHEET_TABLE_THEME_COMMANDS.remove : value.definition ? SHEET_TABLE_THEME_COMMANDS.add : SHEET_TABLE_CONFIG_COMMAND
  const assertCurrent = () => {
    const state = host?.state()
    if (disposed || props.blocked || !state?.active || state.blocked || state.studio !== current || state.userId !== userId
      || state.unitId !== unitId || state.sheetId !== sheetId || current.currentUserId !== userId || current.isDisposed || current.isReadOnly
      || current.activeWorkbookId !== unitId || current.editor.state.activeKind !== 'workbook' || model?.activeSheetId !== sheetId
      || current.getWorkbookModel(unitId) !== model || current.getWorkbookRevision(unitId) !== revision
      || current.editor.history.captureSavepoint(unitId).generation !== history || current.getCommandDisabledReasons(command, unitId).length) {
      throw new Error('当前表格、工作簿或权限已变化，请重新打开表格样式。')
    }
  }
  const input = { unitId, sheetId, tableId, host: 'workbench' as const, expectedRevision: revision,
    expectedHistoryGeneration: history, expectedUserId: userId, ...(value.remove ? { themeName: value.theme }
      : value.definition ? { themeStyleJson: value.definition } : { theme: value.theme }) }
  busy.value = true; error.value = ''
  try {
    assertCurrent()
    if (!current.executeCommandSync(command, bindWorkbookCommandGuard(input, assertCurrent))) return
    const state = host?.state()
    if (disposed || current.isDisposed || !state?.active || state.studio !== current || state.unitId !== unitId || state.sheetId !== sheetId
      || current.currentUserId !== userId || current.activeWorkbookId !== unitId || current.getWorkbookRevision(unitId) !== revision + 1
      || current.editor.history.captureSavepoint(unitId).generation !== history) return
    workbook.value = current.getWorkbookModel(unitId)
    if (table.value && workbook.value?.activeSheetId === sheetId) host?.refresh(current, unitId)
    else emit('close')
  } catch (cause) { error.value = cause instanceof Error ? cause.message : String(cause) }
  finally { busy.value = false }
}
</script>
<template>
  <Drawer title="表格样式" :open="!!table" :size="330" placement="right" :mask="false" :focusable="{ focusTriggerAfterClose: false }" @close="emit('close')">
    <Form v-if="workbook && table" layout="vertical" :disabled="blocked || busy" @submit.prevent>
      <SheetTableThemeFields :workbook="workbook" :theme="table.styleName" :remove="false" :disabled="blocked || busy" immediate
        @change="change" @error="message => { if (message) error = message }" />
      <Alert v-if="error" type="error" show-icon :title="error" role="alert" />
    </Form>
  </Drawer>
</template>
