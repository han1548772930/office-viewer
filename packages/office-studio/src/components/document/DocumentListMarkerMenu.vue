<script setup lang="ts">
import { computed, ref } from 'vue'
import { Button, Checkbox, Form, FormItem, Input, InputNumber, Select } from 'antdv-next'
import type { DocumentListNestingMenuState } from '../../features/document/commands/document-commands'
import { DOCUMENT_LIST_SELECT_COMMAND, documentListMarkerSymbols, documentListMarkerTypes, type DocumentListMarkerMode } from '../../features/document/commands/document-list-marker'

const props = defineProps<{ state: DocumentListNestingMenuState; initialMode: DocumentListMarkerMode; selectableModes: readonly DocumentListMarkerMode[]; disabled?: boolean; locked(id: string): boolean; hidden(id: string): boolean;
  canRestart?: boolean; canContinue?: boolean }>()
const emit = defineEmits<{ execute: [id: string, params?: Record<string, unknown>]; close: []; scope: [mode: DocumentListMarkerMode] }>()
const mode = ref<DocumentListMarkerMode>(props.initialMode)
const page = ref<'main' | 'format' | 'start'>('main')
const form = ref({ prefix: '', suffix: '.', all: true, start: 1 })
const composing = ref(false)
const options = computed(() => [{ value: 'item', label: '当前项' }, { value: 'level', label: '同级项目' }, { value: 'list', label: '整个列表' }])
const formatId = 'docs-list.command.set-prefix-suffix', startId = 'doc.command.restart-list-numbering'
const typeId = 'docs-list.command.set-glyph-type', symbolId = 'docs-list.command.set-glyph-symbol'
const continueId = 'doc.command.continue-list-numbering'
const formatMode = computed(() => form.value.all ? 'list' : 'level')
function unavailable(id: string) {
  if (id === DOCUMENT_LIST_SELECT_COMMAND) return composing.value || props.locked(id) || !props.selectableModes.includes(mode.value)
  if (props.disabled || composing.value || props.locked(id)) return true
  if (id === startId) return !props.canRestart
  if (id === continueId) return !props.canContinue
  return !props.state.markerModes?.includes(id === formatId ? formatMode.value : mode.value)
}
function apply(id: string, params: Record<string, unknown> = {}) {
  if (props.hidden(id) || unavailable(id)) return
  emit('execute', id, id.startsWith('docs-list.') ? { mode: mode.value, ...params } : params)
}
function submit() {
  if (page.value === 'format') apply(formatId, { prefix: form.value.prefix, suffix: form.value.suffix, mode: formatMode.value })
  if (page.value === 'start' && Number.isSafeInteger(form.value.start) && form.value.start >= 1 && form.value.start <= 2147483647) apply(startId, { start: form.value.start })
}
function popupContainer(trigger: HTMLElement) { return trigger.parentElement ?? trigger }
function guard(event: KeyboardEvent) {
  if ((event.isComposing || composing.value || event.keyCode === 229) && ['Enter', 'Escape'].includes(event.key)) {
    event.stopPropagation()
    event.preventDefault()
  }
}
</script>
<template>
  <Form class="document-marker-menu" layout="vertical" :model="form" @finish="submit" @keydown.capture="guard"
    @compositionstart="composing = true" @compositionend="composing = false">
    <template v-if="page === 'main'">
      <FormItem label="应用范围"><Select v-model:value="mode" aria-label="列表标记范围" @change="emit('scope', mode)" :get-popup-container="popupContainer" :options="options" /></FormItem>
      <Button v-if="!hidden(DOCUMENT_LIST_SELECT_COMMAND)" :disabled="unavailable(DOCUMENT_LIST_SELECT_COMMAND)" @click="apply(DOCUMENT_LIST_SELECT_COMMAND)">选择列表文本</Button>
      <div v-if="!hidden(typeId)" class="marker-choices" role="group" aria-label="编号格式">
        <Button v-for="item in documentListMarkerTypes" :key="item.value" :disabled="unavailable(typeId)" @click="apply(typeId, { glyphType: item.value })">{{ item.label }}</Button>
      </div>
      <div v-if="!hidden(symbolId)" class="marker-choices" role="group" aria-label="项目符号">
        <Button v-for="symbol in documentListMarkerSymbols" :key="symbol" :disabled="unavailable(symbolId)" @click="apply(symbolId, { symbol })">{{ symbol }}</Button>
      </div>
      <template v-if="state.kind === 'numbered'">
        <Button v-if="!hidden(formatId)" :disabled="disabled || locked(formatId) || !state.markerModes?.some(value => value !== 'item')" @click="page = 'format'">设置编号前后缀</Button>
        <Button v-if="!hidden(startId)" :disabled="unavailable(startId)" @click="page = 'start'">设置起始编号</Button>
        <Button v-if="!hidden(continueId)" :disabled="unavailable(continueId)" @click="apply(continueId)">继续前一编号</Button>
      </template>
      <Button v-if="!hidden('docs-list.command.promote')" :disabled="unavailable('docs-list.command.promote')" @click="apply('docs-list.command.promote')">提升列表级别</Button>
      <Button v-if="!hidden('docs-list.command.demote')" :disabled="unavailable('docs-list.command.demote')" @click="apply('docs-list.command.demote')">降低列表级别</Button>
    </template>
    <template v-else>
      <template v-if="page === 'format'">
        <FormItem name="prefix" label="前缀"><Input v-model:value="form.prefix" placeholder="无前缀" /></FormItem>
        <FormItem name="suffix" label="后缀"><Input v-model:value="form.suffix" /></FormItem>
        <FormItem><Checkbox v-model:checked="form.all">应用到整个列表</Checkbox></FormItem>
      </template>
      <FormItem v-else name="start" label="起始编号" :rules="[{ required: true, type: 'integer', min: 1, max: 2147483647 }]">
        <InputNumber v-model:value="form.start" :min="1" :max="2147483647" :precision="0" :step="1" />
      </FormItem>
      <div class="marker-choices">
        <Button @click="emit('close')">取消</Button>
        <Button type="primary" html-type="submit" :disabled="unavailable(page === 'format' ? formatId : startId)">确定</Button>
      </div>
    </template>
  </Form>
</template>
<style scoped>
.document-marker-menu { width: 248px; display: grid; gap: 6px; padding: 8px; }
.marker-choices { display: flex; gap: 4px; }
.marker-choices :deep(button) { flex: 1; padding-inline: 0; }
.document-marker-menu :deep(.ant-form-item) { margin-block-end: 0; }
.document-marker-menu :deep(.ant-input-number) { width: 100%; }
</style>
