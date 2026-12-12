<script setup lang="ts">
import { Alert, Button, Modal, theme } from 'antdv-next'
import { computed, ref, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { cloneModel } from '../../domain/serialization.ts'
import type { SheetSelectionRange } from '../sheet-workbench/sheet-selection.ts'
import { getSheetOutlinePromptChoices, type SheetOutlinePromptChoice } from './sheet-outline-command.ts'
import { sheetOutlineErrorMessage } from './sheet-outline-types.ts'
import { useSheetOutlineDialog, useSheetOutlineDialogFocus } from './use-sheet-outline-dialog.ts'

const props = defineProps<{ open: boolean; studio: OfficeStudio; workbookId: string; sheetId: string;
  ranges: readonly SheetSelectionRange[]; operation: 'group' | 'remove' }>()
const emit = defineEmits<{ 'update:open': [open: boolean]; changed: [] }>()
const { token } = theme.useToken()
const appearance = computed(() => ({ '--outline-dialog-text': token.value.colorText, '--outline-dialog-muted': token.value.colorTextSecondary }))
const draftKey = computed(() => `${props.operation}:${props.ranges.map(range =>
  `${range.startRow},${range.endRow},${range.startCol},${range.endCol},${range.rangeType ?? 0}`).join(';')}`)
const controls = useSheetOutlineDialog({
  get studio() { return props.studio }, get workbookId() { return props.workbookId }, get sheetId() { return props.sheetId },
  get open() { return props.open }, get draftKey() { return draftKey.value },
  changed: () => emit('changed'), close: (owner, committed) => focus.close(owner, committed) })
const focus = useSheetOutlineDialogFocus({
  get studio() { return props.studio }, get workbookId() { return props.workbookId }, get sheetId() { return props.sheetId },
  get open() { return props.open }, get draftKey() { return draftKey.value },
  owner: () => controls.owner.value, emitClose: () => emit('update:open', false) })
const groupId = ref(''), selectedRanges = ref<SheetSelectionRange[]>([])
const title = computed(() => props.operation === 'group' ? '分组' : '取消分组')
watch(controls.owner, () => {
  selectedRanges.value = cloneModel([...props.ranges]); groupId.value = crypto.randomUUID()
}, { immediate: true, flush: 'sync' })
const choices = computed(() => {
  const owner = controls.owner.value, sheet = controls.sheet.value
  if (!owner || !sheet) return { values: [], error: '' }
  try { return { values: getSheetOutlinePromptChoices({ unitId: props.workbookId, sheetId: props.sheetId,
    sheet, userId: owner.userId, selections: selectedRanges.value }, props.operation), error: '' } }
  catch (failure) { return { values: [], error: sheetOutlineErrorMessage(failure) } }
})
// Keep the captured ranges visible during a conflict. Only the current owner's choices may publish.
const captured = ref<SheetOutlinePromptChoice[]>([])
watch(controls.owner, () => { captured.value = choices.value.values }, { immediate: true, flush: 'sync' })
const actions = computed(() => controls.stale.value ? captured.value : choices.value.values)
function choose(choice: SheetOutlinePromptChoice): void {
  if (!props.open || controls.busy.value || controls.stale.value || choice.disabled || !choices.value.values.includes(choice)) return
  controls.apply({ ...choice.action, ...(props.operation === 'group' ? { groupId: groupId.value } : {}) })
}
function cancel(): void { if (!controls.busy.value) controls.close() }
</script>

<template>
  <Modal :open="open" :title="title" :root-style="appearance" :width="360" :footer="null" :mask="{ closable: false }"
    :focus-trigger-after-close="false" destroy-on-hidden @cancel="cancel">
    <div class="outline-dialog" :style="appearance">
      <Alert v-if="controls.stale.value" title="选区对应的内容或用户已更改，请重新读取后再操作。" type="warning" show-icon />
      <div class="outline-dialog-choices">
        <div v-for="choice in actions" :key="groupId + choice.axis">
          <Button block :disabled="controls.busy.value || controls.stale.value || choice.disabled" @click="choose(choice)">{{ choice.label }}</Button>
          <div v-if="choice.reason && !controls.stale.value" class="outline-dialog-note">{{ choice.reason }}</div>
        </div>
      </div>
      <Alert v-if="choices.error" :title="choices.error" type="warning" show-icon />
      <Alert v-else-if="!actions.length && !controls.stale.value && controls.owner.value" title="请选择一个连续的单一区域。" type="info" show-icon />
      <Alert v-if="controls.error.value" :title="controls.error.value" type="error" show-icon />
      <div class="outline-dialog-actions">
        <Button v-if="controls.stale.value || controls.error.value || choices.error" :disabled="controls.busy.value" @click="controls.read">重新读取</Button>
        <Button :disabled="controls.busy.value" @click="cancel">取消</Button>
      </div>
    </div>
  </Modal>
</template>

<style scoped>
.outline-dialog { color: var(--outline-dialog-text); display: grid; gap: 16px; }
.outline-dialog-choices { display: grid; gap: 8px; }
.outline-dialog-note { color: var(--outline-dialog-muted); font-size: 12px; line-height: 1.6; margin-top: 4px; }
.outline-dialog-actions { display: flex; justify-content: flex-end; gap: 8px; flex-wrap: wrap; }
</style>
