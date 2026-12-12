<script setup lang="ts">
import { nextTick, onBeforeUnmount, ref, useId } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal, Select, theme } from 'antdv-next'
import type { SheetPrintHeaderFooter } from '../../domain/sheet-print.ts'
import { insertPrintHeaderSymbol, printHeaderPositions, printHeaderSymbols } from '../../features/sheet-print/sheet-print-header-editor.ts'
import { normalizeSheetPrintRender } from '../../features/sheet-print/sheet-print-model.ts'

const props = defineProps<{ initial: SheetPrintHeaderFooter; disabled?: boolean }>()
const emit = defineEmits<{ cancel: []; apply: [value: SheetPrintHeaderFooter] }>()
const id = useId(), { token } = theme.useToken()
const draft = ref({ ...props.initial }), composing = ref(false), error = ref('')
type Position = keyof SheetPrintHeaderFooter
const target = ref<Position>('bottomCenter')
const offsets = new Map<Position, number>()
let ended = false, serial = 0
onBeforeUnmount(() => { ended = true })
function capture(key: Position, event: Event) {
  const node = event.target
  if (ended || !(node instanceof HTMLTextAreaElement)) return
  offsets.set(key, node.selectionDirection === 'backward' ? node.selectionStart : node.selectionEnd)
  if (event.type === 'focus') target.value = key
}
function insert(value: unknown) {
  if (ended || props.disabled || composing.value) return
  const key = target.value, text = draft.value[key]
  const next = insertPrintHeaderSymbol(text, offsets.get(key) ?? text.length, value)
  if (!next) return
  draft.value[key] = next.text
  offsets.set(key, next.caret)
  const request = ++serial
  void nextTick(() => {
    if (ended || request !== serial || props.disabled || composing.value || target.value !== key || draft.value[key] !== next.text) return
    const node = document.getElementById(`${id}-${key}`)
    if (node instanceof HTMLTextAreaElement && node.isConnected) {
      node.focus({ preventScroll: true })
      node.setSelectionRange(next.caret, next.caret)
    }
  })
}
function cancel() {
  if (ended || composing.value) return
  ended = true
  emit('cancel')
}
function submit() {
  if (ended || composing.value || props.disabled) return
  try {
    const value = normalizeSheetPrintRender({ headerFooterSetting: { ...draft.value } }).headerFooterSetting
    ended = true
    emit('apply', value)
  } catch (failure) { error.value = failure instanceof Error ? failure.message : '页眉页脚设置无效。' }
}
</script>

<template>
  <Modal open title="编辑自定义页眉页脚" :width="761" :mask="{ closable: false }" :keyboard="!composing" :closable="!composing" @cancel="cancel">
    <Form layout="vertical" :model="draft" :disabled="disabled" @compositionstart.capture="composing = true" @compositionend.capture="composing = false">
      <Alert v-if="error" :title="error" type="error" show-icon />
      <div class="sheet-print-header-fields">
        <FormItem v-for="field in printHeaderPositions" :key="field.value" :name="field.value" :label="field.label" :html-for="`${id}-${field.value}`">
          <Input.TextArea :id="`${id}-${field.value}`" v-model:value="draft[field.value]" :rows="2" placeholder="点击可添加文本"
            @focus="capture(field.value, $event)" @blur="capture(field.value, $event)" @keyup="capture(field.value, $event)"
            @click="capture(field.value, $event)" @select="capture(field.value, $event)" @input="capture(field.value, $event)" />
        </FormItem>
      </div>
      <div class="sheet-print-header-tools">
        <FormItem label="插入字段至" :html-for="`${id}-target`"><Select :id="`${id}-target`" v-model:value="target" :options="printHeaderPositions" :disabled="disabled || composing" /></FormItem>
        <FormItem label="动态字段" :html-for="`${id}-symbol`"><Select :id="`${id}-symbol`" placeholder="选择字段" :options="printHeaderSymbols" :value="undefined" :disabled="disabled || composing" @select="insert" /></FormItem>
      </div>
    </Form>
    <template #footer>
      <Button :disabled="composing" @click="cancel">取消</Button>
      <Button type="primary" :disabled="disabled || composing" @click="submit">确定</Button>
    </template>
  </Modal>
</template>

<style scoped>
.sheet-print-header-fields, .sheet-print-header-tools { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); column-gap: 16px; }
.sheet-print-header-fields { border-bottom: 1px solid v-bind('token.colorBorderSecondary'); margin-block: 12px; }
.sheet-print-header-tools { grid-template-columns: minmax(0, 1fr) minmax(0, 2fr); }
@media (max-width: 600px) { .sheet-print-header-fields, .sheet-print-header-tools { grid-template-columns: 1fr; } }
</style>
