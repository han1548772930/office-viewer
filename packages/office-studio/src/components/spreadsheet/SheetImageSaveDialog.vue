<script setup lang="ts">
import { computed, inject, reactive, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Modal, Select } from 'antdv-next'
import { sheetImageSaveNames, type SheetImageSaveConfig, type SheetImageSaveRequest } from '../../features/sheet-images/sheet-image-save.ts'
import { SheetImageSavePreviewKey } from './sheet-image-save-preview.ts'
import { useSheetDialogDrag } from './use-sheet-dialog-drag.ts'

const props = defineProps<{ request: SheetImageSaveRequest | null; busy: boolean; error: string }>()
const emit = defineEmits<{ confirm: [config: SheetImageSaveConfig]; cancel: []; closed: [] }>()
const preview = inject(SheetImageSavePreviewKey, undefined)
const { startDrag, renderDialog, resetDrag } = useSheetDialogDrag(() => !!props.request && !props.busy)
const draft = reactive({ address: true, column: false, columnIndex: 0 })
const columns = computed(() => props.request?.columns.map(column => ({ label: column.label, value: column.index })) ?? [])
watch(() => props.request, request => {
  resetDrag()
  draft.address = true
  draft.column = false
  draft.columnIndex = request?.columns[0]?.index ?? 0
}, { immediate: true, flush: 'sync' })
watch([() => props.request, () => draft.column ? draft.columnIndex : undefined], ([request, column], _, cleanup) => {
  if (!request || column === undefined) return
  preview?.set(request, column)
  cleanup(() => preview?.set(request))
}, { immediate: true })
const config = computed<SheetImageSaveConfig>(() => ({
  fileNameParts: [...(draft.address ? ['cellAddress' as const] : []), ...(draft.column ? ['columnValue' as const] : [])],
  columnIndex: draft.column ? draft.columnIndex : undefined,
}))
const names = computed(() => {
  const request = props.request
  return request ? sheetImageSaveNames({ ...request, entries: request.entries.slice(0, 5) }, config.value) : []
})
function confirm(): void {
  if (!props.busy && props.request?.entries.length) emit('confirm', config.value)
}
</script>
<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="Boolean(request)" :width="360" :confirm-loading="busy"
    :modal-render="renderDialog" :focus-trigger-after-close="false" :mask="{ closable: false }" destroy-on-hidden
    :ok-button-props="{ disabled: !request?.entries.length }" ok-text="保存" cancel-text="取消" @ok="confirm" @cancel="emit('cancel')">
    <template #title><span class="image-save-title" @pointerdown="startDrag">批量保存图片{{ request ? ` (${request.target})` : '' }}</span></template>
    <Form layout="vertical" :model="draft" :preserve="false" :disabled="busy" @submit.prevent="confirm">
      <FormItem label="图片数量">{{ request?.entries.length ?? 0 }}</FormItem>
      <FormItem label="文件名组成">
        <div class="image-name-parts">
          <Checkbox :checked="draft.address" :disabled="busy || !columns.length"
            @update:checked="value => { if (value || draft.column) draft.address = value }">单元格地址</Checkbox>
          <Checkbox v-if="columns.length" :checked="draft.column" :disabled="busy"
            @update:checked="value => { if (value || draft.address) draft.column = value }">指定列的内容</Checkbox>
        </div>
      </FormItem>
      <FormItem v-if="draft.column" label="文件名列"><Select v-model:value="draft.columnIndex" :options="columns" aria-label="图片文件名列" /></FormItem>
      <FormItem label="文件名预览"><div v-for="name in names" :key="name" class="image-save-name">{{ name }}</div></FormItem>
      <Alert v-if="error" type="error" :title="error" show-icon />
    </Form>
  </Modal>
</template>
<style scoped>
.image-save-title { display: block; margin-inline-end: 28px; cursor: move; touch-action: none; user-select: none; overflow-wrap: anywhere; }
.image-name-parts { display: flex; flex-direction: column; gap: 8px; }
.image-save-name { overflow-wrap: anywhere; }
</style>
