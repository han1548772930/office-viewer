<script setup lang="ts">
import { nextTick, onMounted, onUnmounted, ref } from 'vue'
import { Form, FormItem, Input, Modal } from 'antdv-next'
import type { InputRef } from 'antdv-next'
import type { SheetTabActionRequest } from '../../features/sheet-workbench/use-sheet-tab-actions.ts'
import { validateSheetName } from '../../features/sheet-workbench/sheet-workbench.ts'

const props = defineProps<{ request: SheetTabActionRequest; sheets: readonly { id: string; name: string }[];
  current: (request: SheetTabActionRequest) => boolean; editorOwner?: string }>()
const emit = defineEmits<{ confirm: [name: string, requestId: number, restoreFocus: boolean]; cancel: [requestId: number] }>()
const input = ref<InputRef | null>(null), draft = ref(props.request.name), error = ref('')
let alive = true, composing = false, blurredWhileComposing = false, closing = false, focusTimer: ReturnType<typeof setTimeout> | undefined
const current = () => alive && !closing && props.current(props.request)
function focusEditor(select = true) {
  if (focusTimer !== undefined) clearTimeout(focusTimer)
  void nextTick(() => {
    if (!current()) return
    focusTimer = setTimeout(() => {
      focusTimer = undefined
      if (!current() || error.value) return
      input.value?.focus({ preventScroll: true, cursor: select ? 'all' : 'end' })
    }, 0)
  })
}
function commit(restoreFocus = false) {
  if (!current() || error.value) return
  if (composing) { blurredWhileComposing = true; return }
  const name = draft.value.trim(), validation = validateSheetName(name, props.sheets, props.request.sheetId)
  if (!validation.valid) { error.value = validation.message; return }
  emit('confirm', name, props.request.requestId, restoreFocus)
}
function keydown(event: KeyboardEvent) {
  event.stopPropagation()
  if (composing || event.isComposing || event.keyCode === 229) return
  if (event.key === 'Enter') { event.preventDefault(); commit(true) }
  else if (event.key === 'Escape') { event.preventDefault(); closing = true; emit('cancel', props.request.requestId) }
}
function compositionEnd(event: CompositionEvent) {
  composing = false
  if (!current()) return
  if (event.target instanceof HTMLInputElement) draft.value = event.target.value.slice(0, 31)
  if (blurredWhileComposing) { blurredWhileComposing = false; commit() }
}
function paste(event: ClipboardEvent) {
  if (composing || !current() || !(event.target instanceof HTMLInputElement)) return
  const text = event.clipboardData?.getData('text/plain')
  event.preventDefault()
  if (!text) return
  const target = event.target, first = target.selectionStart ?? draft.value.length, last = target.selectionEnd ?? first
  const inserted = text.replace(/\s/g, ''), next = (draft.value.slice(0, first) + inserted + draft.value.slice(last)).slice(0, 31)
  draft.value = next
  void nextTick(() => { if (current()) input.value?.setSelectionRange(Math.min(first + inserted.length, next.length), Math.min(first + inserted.length, next.length)) })
}
onMounted(() => focusEditor())
onUnmounted(() => { alive = false; if (focusTimer !== undefined) clearTimeout(focusTimer) })
</script>

<template>
  <Form layout="inline" class="sheet-tab-rename" :data-ribbon-editor-owner="editorOwner" @submit.prevent @pointerdown.stop @contextmenu.stop.prevent>
    <FormItem><Input ref="input" v-model:value="draft" size="small" aria-label="工作表名称" :maxlength="31" :change-on-composing="false"
      :style="{ width: `${Math.max(72, Math.min(260, (draft.length + 2) * 12))}px` }" @keydown="keydown" @blur="commit()"
      @compositionstart="composing = true" @compositionend="compositionEnd" @paste="paste" /></FormItem>
  </Form>
  <Modal :open="Boolean(error)" title="工作表名称错误" ok-text="确定" cancel-text="取消" :width="360" :focusable="{ focusTriggerAfterClose: false }"
    @ok="error = ''" @cancel="error = ''" :closable="{ afterClose: () => focusEditor() }"><span role="alert">{{ error }}</span></Modal>
</template>

<style scoped>
.sheet-tab-rename { display: inline-flex; align-items: center; height: 100%; }
.sheet-tab-rename :deep(.ant-form-item) { margin: 0; }
.sheet-tab-rename :deep(.ant-input) { box-sizing: border-box; font: inherit; font-size: 12px; padding: 2px 7px; }
</style>
