<script setup lang="ts">
import { nextTick, onBeforeUnmount, ref, useId } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal, Select, theme } from 'antdv-next'
import type { SheetPrintHeaderFooter } from '../../domain/sheet-print.ts'
import { insertPrintHeaderSymbol, printHeaderFieldInput, printHeaderSelection, printHeaderPositions, printHeaderSymbols } from '../../features/sheet-print/sheet-print-header-editor.ts'
import { normalizeSheetPrintRender } from '../../features/sheet-print/sheet-print-model.ts'

const props = defineProps<{ initial: SheetPrintHeaderFooter; disabled?: boolean }>()
const emit = defineEmits<{ cancel: []; apply: [value: SheetPrintHeaderFooter] }>()
const id = useId(), { token } = theme.useToken()
const draft = ref({ ...props.initial }), composing = ref(false), error = ref('')
type Position = keyof SheetPrintHeaderFooter
const target = ref<Position>('bottomCenter')
const offsets = new Map<Position, { start: number; end: number; text: string }>()
const nodes = new Map<Position, HTMLTextAreaElement>()
let ended = false, serial = 0
onBeforeUnmount(() => { ended = true })
function capture(key: Position, event: Event) {
  const node = event.target
  if (ended || !(node instanceof HTMLTextAreaElement)) return
  nodes.set(key, node)
  offsets.set(key, { start: node.selectionStart, end: node.selectionEnd, text: node.value })
  if (event.type === 'focus') target.value = key
}
function insert(value: unknown) {
  if (ended || props.disabled || composing.value) return
  const key = target.value, text = draft.value[key]
  const saved = offsets.get(key)
  if (saved && saved.text !== text) return
  const next = insertPrintHeaderSymbol(text, saved?.start ?? text.length, value, saved?.end)
  if (next) applyEdit(key, next)
}
// Expand before the browser reads the cut selection or inserts clipboard text.
// Keep the native clipboard operation and its undo entry together.
function prepareClipboard(event: Event) {
  const node = event.target, key = target.value
  if (ended || props.disabled || composing.value || event.defaultPrevented || !(node instanceof HTMLTextAreaElement)
    || nodes.get(key) !== node || draft.value[key] !== node.value || event.type === 'cut' && node.selectionStart === node.selectionEnd) return
  const range = printHeaderSelection(node.value, node.selectionStart, node.selectionEnd)
  if (!range || range.start === node.selectionStart && range.end === node.selectionEnd) return
  node.setSelectionRange(range.start, range.end, node.selectionDirection)
  capture(key, event)
}
function beforeInput(event: Event) {
  const node = event.target, input = event as InputEvent
  if (ended || props.disabled || composing.value || input.isComposing || !event.cancelable || event.defaultPrevented
    || !(node instanceof HTMLTextAreaElement)) return
  const key = target.value
  if (nodes.get(key) !== node || draft.value[key] !== node.value) return
  const next = printHeaderFieldInput(node.value, node.selectionStart, node.selectionEnd, input.inputType, input.data)
  if (!next) return
  event.preventDefault()
  applyEdit(key, next)
}
function applyEdit(key: Position, next: { text: string; caret: number }) {
  draft.value[key] = next.text
  offsets.set(key, { start: next.caret, end: next.caret, text: next.text })
  const request = ++serial
  void nextTick(() => {
    if (ended || request !== serial || props.disabled || composing.value || target.value !== key || draft.value[key] !== next.text) return
    const node = nodes.get(key) ?? document.getElementById(`${id}-${key}`)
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
      <div class="sheet-print-header-fields" @beforeinput.capture="beforeInput" @cut.capture="prepareClipboard" @paste.capture="prepareClipboard">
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
