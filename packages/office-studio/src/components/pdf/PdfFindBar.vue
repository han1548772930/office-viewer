<script setup lang="ts">
import { ref } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, Spin, Tooltip, theme } from 'antdv-next'
import { ChevronDown, ChevronUp, ReplaceAll, Search, X } from 'lucide-vue-next'
import { PDF_WORKBENCH_ACTIONS as actions } from '../../features/pdf/pdf-workbench-actions.ts'

const props = defineProps<{ query: string; matchCase: boolean; wholeWord: boolean; index: number; count: number; busy: boolean; truncated?: boolean; error: string;
  hasPageHits: boolean; hasDocumentHits: boolean; searched: boolean; editable: boolean; replaceOpen: boolean; replacement: string; replacing: boolean; replaced?: number; replaceError: string;
  isShortcutEnabled?: () => boolean; isActionDisabled?: (action: string) => boolean; searchDisabled?: boolean }>()
const emit = defineEmits<{
  'update:query': [value: string]
  'update:matchCase': [value: boolean]
  'update:wholeWord': [value: boolean]
  'update:replacement': [value: string]
  'update:replaceOpen': [value: boolean]
  step: [direction: -1 | 1]
  replace: [scope: 'page' | 'document']
  cancelReplacement: []
  close: []
}>()
const { token } = theme.useToken()
const input = ref<{ focus(options?: { preventScroll?: boolean }): void }>()
const composing = ref(false)
const composingReplacement = ref(false)

function setQuery(value: string): void {
  if (!composing.value && value !== props.query) emit('update:query', value)
}

function endComposition(event: CompositionEvent): void {
  composing.value = false
  const target = event.target
  if (target instanceof HTMLInputElement) setQuery(target.value)
}

function setReplacement(value: string): void {
  if (!composingReplacement.value && value !== props.replacement) emit('update:replacement', value)
}

function endReplacementComposition(event: CompositionEvent): void {
  composingReplacement.value = false
  const target = event.target
  if (target instanceof HTMLInputElement) setReplacement(target.value)
}

function acceptsShortcut(event: KeyboardEvent): boolean {
  return !event.defaultPrevented && !event.ctrlKey && !event.metaKey && !event.altKey && !event.repeat
    && !composing.value && !composingReplacement.value && !event.isComposing && event.keyCode !== 229
    && props.isShortcutEnabled?.() !== false
}

function enter(event: KeyboardEvent): void {
  if (!acceptsShortcut(event) || props.replacing) return
  event.preventDefault()
  if (props.isActionDisabled?.(event.shiftKey ? actions.findPrevious : actions.findNext)) return
  emit('step', event.shiftKey ? -1 : 1)
}

function escape(event: KeyboardEvent): void {
  if (!acceptsShortcut(event) || event.shiftKey) return
  event.preventDefault()
  event.stopPropagation()
  if (props.isActionDisabled?.(actions.closeFind)) return
  emit('close')
}

defineExpose({ focus: () => input.value?.focus({ preventScroll: true }), isComposing: () => composing.value || composingReplacement.value })
</script>

<template>
  <Form class="pdf-find" layout="inline" role="search" aria-label="PDF 查找" @submit.prevent @keydown.esc="escape">
    <FormItem class="pdf-find-query"><Input ref="input" :value="query" :maxlength="1024" size="small" placeholder="在 PDF 中查找" :disabled="replacing || searchDisabled"
      aria-label="在 PDF 中查找" @update:value="setQuery" @press-enter="enter" @compositionstart="composing = true" @compositionend="endComposition">
      <template #prefix><Search :size="14" aria-hidden="true" /></template>
    </Input></FormItem>
    <span class="pdf-find-count" aria-live="polite">
      <Spin v-if="busy" size="small" aria-label="正在查找" />
      <template v-else-if="searched">{{ count ? `${index < 0 ? '—' : index + 1} / ${count}${truncated ? '+' : ''}` : '无结果' }}</template>
    </span>
    <Tooltip title="上一个结果"><Button size="small" type="text" aria-label="上一个结果" :disabled="busy || replacing || !count || composing || composingReplacement || isActionDisabled?.(actions.findPrevious)" @click="emit('step', -1)"><template #icon><ChevronUp :size="15" /></template></Button></Tooltip>
    <Tooltip title="下一个结果"><Button size="small" type="text" aria-label="下一个结果" :disabled="busy || replacing || !count || composing || composingReplacement || isActionDisabled?.(actions.findNext)" @click="emit('step', 1)"><template #icon><ChevronDown :size="15" /></template></Button></Tooltip>
    <FormItem><Checkbox :checked="matchCase" :disabled="composing || composingReplacement || replacing || searchDisabled" @update:checked="emit('update:matchCase', $event)">区分大小写</Checkbox></FormItem>
    <FormItem><Checkbox :checked="wholeWord" :disabled="composing || composingReplacement || replacing || searchDisabled" @update:checked="emit('update:wholeWord', $event)">全词匹配</Checkbox></FormItem>
    <Tooltip v-if="editable" title="查找和替换"><Button type="text" size="small" aria-label="查找和替换" :aria-expanded="replaceOpen" :disabled="composing || composingReplacement || isActionDisabled?.(actions.toggleReplace)" @click="emit('update:replaceOpen', !replaceOpen)"><template #icon><ReplaceAll :size="15" /></template></Button></Tooltip>
    <Tooltip title="关闭查找"><Button type="text" size="small" aria-label="关闭查找" :disabled="composing || composingReplacement || isActionDisabled?.(actions.closeFind)" @click="emit('close')"><template #icon><X :size="15" /></template></Button></Tooltip>
    <Alert v-if="error" class="pdf-find-error" type="error" :title="error" show-icon />
    <!-- Univer find-replace operations share navigation, close and replacement commands. -->
    <div v-if="editable && replaceOpen" class="pdf-replace-row" role="group" aria-label="PDF 替换">
      <FormItem class="pdf-find-query"><Input :value="replacement" :maxlength="65536" size="small" placeholder="替换为" aria-label="替换为" :disabled="replacing"
        @update:value="setReplacement" @compositionstart="composingReplacement = true" @compositionend="endReplacementComposition" /></FormItem>
      <Button size="small" :disabled="!hasPageHits || searchDisabled || composing || composingReplacement || replacing || busy || isActionDisabled?.(actions.replacePage)" @click="emit('replace', 'page')">替换本页全部</Button>
      <Button size="small" :disabled="!hasDocumentHits || searchDisabled || composing || composingReplacement || replacing || busy || isActionDisabled?.(actions.replaceDocument)" @click="emit('replace', 'document')">替换全文档</Button>
      <template v-if="replacing"><Spin size="small" aria-label="正在替换" /><Button size="small" :disabled="isActionDisabled?.(actions.cancelReplacement)" @click="emit('cancelReplacement')">取消替换</Button></template>
      <span v-else-if="replaced !== undefined" class="pdf-find-count" role="status">已替换 {{ replaced }} 处</span>
      <Alert v-if="replaceError" class="pdf-find-error" type="error" :title="replaceError" show-icon />
    </div>
  </Form>
</template>

<style scoped>
.pdf-find { display: flex; flex-wrap: wrap; align-items: center; gap: 5px; padding: 4px 9px; border-block-end: 1px solid v-bind('token.colorBorderSecondary'); background: v-bind('token.colorBgContainer'); }
.pdf-replace-row { flex: 1 0 100%; display: flex; flex-wrap: wrap; align-items: center; gap: 5px; }
.pdf-find :deep(.ant-form-item) { margin: 0; }
.pdf-find-query { flex: 0 1 220px; min-width: 132px; }
.pdf-find-count { min-width: 54px; color: v-bind('token.colorTextSecondary'); font-size: 12px; font-variant-numeric: tabular-nums; text-align: center; }
.pdf-find-error { flex-basis: 100%; }
</style>
