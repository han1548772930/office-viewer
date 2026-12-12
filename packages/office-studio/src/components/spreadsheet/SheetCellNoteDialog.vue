<script setup lang="ts">
import { reactive, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal, Select, Space, Switch } from 'antdv-next'
import { SHEET_CELL_NOTE_TEXT_LIMIT, type SheetCellNote } from '../../domain/sheet-cell-notes'
import type { SheetCellNoteChange } from '../../api/sheet-cell-note-commands'

import { useSheetCommentInput } from './use-sheet-comment-input'

const props = defineProps<{ open: boolean; address?: string; note?: SheetCellNote; editable: boolean; anchors?: string[]; error?: string;
  saveLocked?: boolean; removeLocked?: boolean }>()
const emit = defineEmits<{ close: []; closed: []; save: [change: SheetCellNoteChange]; remove: []; select: [key: string] }>()
const draft = reactive({ text: '', visible: false })
const { field, session, busy, reset, focus, submit, composition, keydown } = useSheetCommentInput(() => props.open && props.editable)
watch(() => [props.open, props.address, props.note, props.editable] as const, ([open, , note, editable]) => {
  reset()
  if (open && editable) focus()
  draft.text = open ? note?.text ?? '' : ''; draft.visible = open && note?.visible === true
}, { immediate: true, flush: 'sync' })
function save(): void {
  if (props.open && props.editable && !props.saveLocked && (draft.text.length <= SHEET_CELL_NOTE_TEXT_LIMIT || draft.text === props.note?.text)) submit(() => emit('save', { ...draft }))
}
function remove(): void {
  if (props.open && props.note && props.editable && !props.removeLocked) submit(() => emit('remove'))
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" :title="[note ? (editable ? '编辑批注' : '查看批注') : '添加批注', address].filter(Boolean).join(' · ')"
    :width="480" @cancel="!busy && emit('close')">
    <Alert v-if="error" :message="error" type="error" show-icon />
    <Form :model="draft" layout="vertical">
      <FormItem v-if="anchors && anchors.length > 1" label="合并区域中的批注">
        <Select :disabled="busy" :value="address" :options="anchors.map(key => ({ value: key, label: key }))" aria-label="批注锚点" @change="value => !busy && typeof value === 'string' && emit('select', value)" />
      </FormItem>
      <FormItem v-if="note?.author" label="作者">{{ note.author }}</FormItem>
      <div :key="session" ref="field" @compositionstart.capture="composition" @compositionend.capture="composition" @keydown="keydown">
        <FormItem name="text" label="批注">
          <Input.TextArea aria-label="批注" v-model:value="draft.text" :read-only="!editable" :rows="6" :maxlength="Math.max(SHEET_CELL_NOTE_TEXT_LIMIT, note?.text.length ?? 0)" />
        </FormItem>
      </div>
      <FormItem name="visible" label="始终显示在工作表上">
        <Switch v-model:checked="draft.visible" :disabled="busy || !editable" />
      </FormItem>
    </Form>
    <template #footer>
      <Space>
        <Button v-if="note && editable" :disabled="busy || removeLocked" danger @click="remove">删除批注</Button>
        <Button :disabled="busy" @click="emit('close')">{{ editable ? '取消' : '关闭' }}</Button>
        <Button v-if="editable" type="primary" :disabled="busy || saveLocked || draft.text.length > SHEET_CELL_NOTE_TEXT_LIMIT && draft.text !== note?.text" @click="save">保存</Button>
      </Space>
    </template>
  </Modal>
</template>
