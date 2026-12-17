<script setup lang="ts">
import { PdfFieldKind, PdfFieldValueKind } from '../../features/pdf/pdf-kinds.ts'
import { Alert, Button, Checkbox, Form, FormItem, Input, InputNumber, Modal, Select, Space } from 'antdv-next'
import { computed, ref, useId, watch } from 'vue'
import type { PdfFormField } from '../../features/pdf/pdf-form-model.ts'
import { recordingParameter, type PdfRecordingParameter } from '../../features/pdf/pdf-recording-parameters.ts'
import type { PdfSequenceCommand, PdfSequenceStep } from '../../features/pdf/pdf-command-sequence.ts'

const props = defineProps<{ fields: readonly PdfFormField[]; steps?: readonly PdfSequenceStep[]; error?: string; locked: boolean }>()
const emit = defineEmits<{ close: []; closed: []; save: [order: number[], edits: PdfRecordingParameter[]]; change: [] }>()
const names: Record<PdfSequenceCommand, string> = {
  'pdf.command.recognize-text': '识别页面文字',
  'pdf.command.change-pages': '更改页面', 'pdf.command.page-numbers': '设置页码',
  'pdf.command.add-link': '添加链接', 'pdf.command.update-link': '编辑链接', 'pdf.command.remove-link': '删除链接',
  'pdf.command.add-annotation': '添加批注', 'pdf.command.update-annotation': '编辑批注', 'pdf.command.move-element': '调整元素层次',
  'pdf.command.move-annotation': '调整批注层次', 'pdf.command.remove-annotation': '删除批注', 'pdf.command.clear-active-page-ink': '清除本页笔迹',
  'pdf.command.add-content-object': '添加对象', 'pdf.command.update-content-object': '编辑对象', 'pdf.command.crop-image': '裁剪图片',
  'pdf.command.move-content-object': '调整对象层次', 'pdf.command.remove-content-object': '删除对象',
  'pdf.command.set-form-field-value': '填写表单', 'pdf.command.clear-form-fields': '清空表单', 'pdf.command.reset-form-fields': '重置表单',
}
const id = useId(), order = ref<number[]>([]), selected = ref(0)
const edits = ref(new Map<number, PdfRecordingParameter>())
const parameter = computed(() => {
  const index = selected.value, step = props.steps?.[index]
  return step ? edits.value.get(index) ?? recordingParameter(step, index) : undefined
})
const widgets = computed(() => {
  const step = props.steps?.[selected.value]
  if (step?.id !== 'pdf.command.set-form-field-value') return []
  const matches = props.fields.filter(field => field.fieldId === step.params.fieldId)
  return matches.some(field => field.password || field.noExport) ? [] : matches
})
const field = computed(() => widgets.value[0])
const fieldLocked = computed(() => props.locked || !widgets.value.some(widget => !widget.readOnly))
const states = computed(() => Array.from(new Set(widgets.value.flatMap(widget => widget.onValue ? [widget.onValue] : [])),
  value => ({ value, label: value })))
const labels = { objectText: '文本框文字', button: '按钮状态', choice: '表单选项', degrees: '旋转角度', start: '起始页码', url: '链接地址', content: '批注内容', text: '表单文字' }
const angles = [{ value: 90, label: '顺时针 90°' }, { value: -90, label: '逆时针 90°' }, { value: 180, label: '旋转 180°' }]
function setValue(value: unknown) {
  const current = parameter.value
  if (!current || props.locked) return
  if (current.field === 'degrees' && (value === -90 || value === 90 || value === 180)) edits.value.set(current.index, { ...current, value })
  else if (current.field === 'start') edits.value.set(current.index, { ...current, value: typeof value === 'number' ? value : 0 })
  else if (current.field === PdfFieldValueKind.CHOICE) {
    if (fieldLocked.value) return
    const values = Array.isArray(value) ? value : typeof value === 'string' ? [value] : []
    if (!values.every(item => typeof item === 'string')) return
    edits.value.set(current.index, { ...current, value: [...values] })
  } else if (current.field === PdfFieldValueKind.BUTTON) {
    if (fieldLocked.value || value != null && !states.value.some(option => option.value === value)) return
    edits.value.set(current.index, { ...current, value: typeof value === 'string' ? value : null })
  } else if (current.field !== 'degrees' && typeof value === 'string') edits.value.set(current.index, { ...current, value })
  emit('change')
}
function save() {
  if (!props.locked) emit('save', [...order.value], Array.from(edits.value.values(), edit => ({ ...edit })))
}
const position = computed(() => order.value.indexOf(selected.value))
const pageChanges = {
  insert: '插入页面', delete: '删除页面', 'delete-many': '批量删除页面', move: '移动页面',
  reorder: '重排页面', rotate: '旋转页面', 'rotate-many': '批量旋转页面',
}
const options = computed(() => order.value.flatMap((value, index) => {
  const step = props.steps?.[value]
  if (!step) return []
  const detail = step.id === 'pdf.command.change-pages' ? ` · ${pageChanges[step.params.change.type]}` : ''
  return { value, label: `${index + 1}. ${names[step.id]}${detail}（原第 ${value + 1} 步）` }
}))
function reset() {
  edits.value.clear()
  order.value = props.steps?.map((_, i) => i) ?? []
  selected.value = 0
  emit('change')
}
watch(() => props.steps, reset, { immediate: true })
function edit(offset: -1 | 0 | 1) {
  const at = position.value
  if (props.locked || at < 0 || at + offset < 0 || at + offset >= order.value.length || !offset && order.value.length === 1) return
  order.value.splice(at, 1)
  if (offset) order.value.splice(at + offset, 0, selected.value)
  else {
    edits.value.delete(selected.value)
    selected.value = order.value[Math.min(at, order.value.length - 1)]!
  }
  emit('change')
}
</script>

<template>
  <Modal :open="!!steps" title="编辑录制步骤" width="min(480px, calc(100vw - 24px))" ok-text="保存步骤" cancel-text="取消"
    :ok-button-props="{ disabled: locked || !order.length }" :focusable="{ focusTriggerAfterClose: false }"
    :closable="{ afterClose: () => emit('closed') }" destroy-on-hidden @cancel="emit('close')" @ok="save">
    <Form v-if="steps" layout="vertical" @submit.prevent>
      <FormItem label="回放顺序" :html-for="id">
        <Select :id="id" v-model:value="selected" :options="options" />
      </FormItem>
      <FormItem v-if="parameter" :key="parameter.index" :label="labels[parameter.field]" :html-for="`${id}-field`">
        <Select v-if="parameter.field === 'degrees'" :id="`${id}-field`" :value="parameter.value" :disabled="locked" :options="angles" @update:value="setValue" />
        <InputNumber v-else-if="parameter.field === 'start'" :id="`${id}-field`" :value="parameter.value || null" :disabled="locked"
          :min="1" :max="Number.MAX_SAFE_INTEGER" :precision="0" @update:value="setValue" />
        <Input v-else-if="parameter.field === 'url'" :id="`${id}-field`" :value="parameter.value" :disabled="locked" :maxlength="4096" @update:value="setValue" />
        <template v-else-if="parameter.field === PdfFieldValueKind.BUTTON">
          <Checkbox v-if="field?.kind === PdfFieldKind.CHECKBOX && states.length === 1" :id="`${id}-field`" :disabled="fieldLocked"
            :checked="parameter.value === field.onValue" @update:checked="checked => setValue(checked ? field?.onValue : null)">{{ field.label }}</Checkbox>
          <Select v-else :id="`${id}-field`" :value="parameter.value ?? undefined" :disabled="fieldLocked"
            :allow-clear="!field?.noToggleToOff" :options="states" @update:value="setValue" />
        </template>
        <Select v-else-if="parameter.field === PdfFieldValueKind.CHOICE" :id="`${id}-field`" :disabled="fieldLocked" :options="field?.options.slice()"
          :value="field?.multiSelect ? parameter.value.slice() : parameter.value[0]" :mode="field?.multiSelect ? 'multiple' : undefined"
          allow-clear @update:value="setValue" />
        <Input.TextArea v-else :id="`${id}-field`" :value="parameter.value" :disabled="parameter.field === PdfFieldValueKind.TEXT ? fieldLocked : locked" :rows="3" @update:value="setValue" />
      </FormItem>
      <Space wrap>
        <Button :disabled="locked || position <= 0" @click="edit(-1)">上移</Button>
        <Button :disabled="locked || position >= order.length - 1" @click="edit(1)">下移</Button>
        <Button :disabled="locked || order.length < 2" danger @click="edit(0)">删除步骤</Button>
        <Button :disabled="locked" @click="reset">还原顺序和步骤</Button>
      </Space>
      <p>保留 {{ order.length }} / {{ steps.length }} 步。保存后点击“回放录制”执行。</p>
      <Alert v-if="error" type="error" :title="error" show-icon />
    </Form>
  </Modal>
</template>
