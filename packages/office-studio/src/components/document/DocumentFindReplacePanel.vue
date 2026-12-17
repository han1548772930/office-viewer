<script setup lang="ts">
import { DocHostKind, DocNoteKind } from '../../domain/document-kinds'
import { computed, onUnmounted, ref, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, Pagination, Select, Tag, Tooltip, theme } from 'antdv-next'
import { ChevronLeft, ChevronRight, Search, X } from 'lucide-vue-next'
import type { DocumentContentSearchMatch, DocumentSearchScope } from '../../features/document/services/document-content-search'
import type { DocumentSearchReplaceResult } from '../../api/document-search-commands'

const props = defineProps<{
  query: string; replacement: string; caseSensitive: boolean; wholeWord: boolean; inSelection: boolean; scope: DocumentSearchScope
  replaceRevealed: boolean; revealDisabled: boolean; isShortcutEnabled: () => boolean
  matches: readonly DocumentContentSearchMatch[]; selectedIndex: number; disabled?: boolean; selectionAvailable: boolean
  canReplaceCurrent: boolean; canReplaceAll: boolean; error?: string; result?: Pick<DocumentSearchReplaceResult, 'success' | 'failure'>
  busy?: boolean; progress?: number; status?: string; label: (key: string, fallback: string) => string
}>()
const emit = defineEmits<{
  'update:query': [value: string]; 'update:replacement': [value: string]; 'update:caseSensitive': [value: boolean]
  'update:wholeWord': [value: boolean]; 'update:inSelection': [value: boolean]; 'update:scope': [value: DocumentSearchScope]
  revealReplace: []; next: []; previous: []; replace: []; replaceAll: []; select: [match: DocumentContentSearchMatch]; close: []; cancel: []; composing: [value: boolean]
}>()
const { token } = theme.useToken()
const findInput = ref<{ focus: (options?: { preventScroll?: boolean }) => void }>()
const form = computed(() => ({ query: props.query, replacement: props.replacement, scope: props.scope,
  caseSensitive: props.caseSensitive, wholeWord: props.wholeWord, inSelection: props.inSelection }))
const composingFields = new Set<string>()
const composing = ref(false), page = ref(1), resultsOpen = ref(false)
const pageSize = 40
const visibleMatches = computed(() => props.matches.slice((page.value - 1) * pageSize, page.value * pageSize))
const scopeOptions = computed(() => [
  { value: 'current', label: props.label('scope-current', '当前内容区') },
  { value: 'body', label: props.label('scope-body', '正文') },
  { value: 'all', label: props.label('scope-all', '整个文档') },
])
watch(() => props.matches, () => { page.value = Math.max(1, Math.min(page.value, Math.ceil(props.matches.length / pageSize))) })
watch(() => props.selectedIndex, index => { if (index >= 0) page.value = Math.floor(index / pageSize) + 1 })
function setComposing(field: string, value: boolean) {
  if (value) composingFields.add(field); else composingFields.delete(field)
  composing.value = composingFields.size > 0; emit('composing', composing.value)
}
function acceptsShortcut(event: KeyboardEvent) {
  return !event.defaultPrevented && !event.repeat && !event.ctrlKey && !event.metaKey && !event.altKey
    && !composing.value && !event.isComposing && event.keyCode !== 229 && props.isShortcutEnabled()
}
function navigateFromQuery(event: KeyboardEvent) {
  if (!acceptsShortcut(event) || props.disabled || props.busy) return
  event.preventDefault()
  if (event.shiftKey) emit('previous')
  else emit('next')
}
function escape(event: KeyboardEvent) {
  if (!acceptsShortcut(event) || event.shiftKey || props.disabled) return
  event.preventDefault(); event.stopPropagation(); emit('close')
}
function location(match: DocumentContentSearchMatch): string {
  const host = match.host
  if (!host) return props.label('body', '正文')
  if (host.kind === DocHostKind.Story) return `${host.sectionId} · ${host.story.toLowerCase().includes('header') ? '页眉' : '页脚'}`
  if (host.kind === DocHostKind.Note) return `${host.noteKind === DocNoteKind.Footnote ? '脚注' : '尾注'} · ${host.noteId}`
  return `${host.noteKind === DocNoteKind.Footnote ? '脚注' : '尾注'} · ${{ separator: '分隔符', continuationSeparator: '续页分隔符', continuationNotice: '续页提示' }[host.decoration]}`
}
function focus() { findInput.value?.focus({ preventScroll: true }) }
onUnmounted(() => { composingFields.clear(); emit('composing', false) })
defineExpose({ focus })
</script>

<template>
  <Form class="find-replace-toolbar" :model="form" layout="inline" :style="{ color: token.colorText, background: token.colorBgContainer, borderColor: token.colorBorderSecondary }" @submit.prevent @keydown.esc="escape">
    <div class="find-row">
      <Search :size="14" aria-hidden="true" />
      <FormItem name="query" :label="label('find-placeholder', 'Find')" :colon="false" class="search-text-field">
        <Input ref="findInput" :value="query" data-document-search-input variant="borderless" :disabled="disabled" :maxlength="32768"
          :placeholder="label('find-placeholder', 'Find')" :aria-label="label('find-placeholder', 'Find')"
          @update:value="emit('update:query', $event)" @press-enter="navigateFromQuery" @compositionstart="setComposing('query', true)" @compositionend="setComposing('query', false)" />
      </FormItem>
      <span class="match-count" aria-live="polite">{{ `${selectedIndex >= 0 ? selectedIndex + 1 : 0} / ${matches.length}` }}</span>
      <Tooltip :title="label('previous', 'Previous match')"><Button type="text" size="small" :disabled="disabled || busy || composing || !matches.length" :aria-label="label('previous', 'Previous match')" @mousedown.prevent @click="emit('previous')"><ChevronLeft :size="14" /></Button></Tooltip>
      <Tooltip :title="label('next', 'Next match')"><Button type="text" size="small" :disabled="disabled || busy || composing || !matches.length" :aria-label="label('next', 'Next match')" @mousedown.prevent @click="emit('next')"><ChevronRight :size="14" /></Button></Tooltip>
      <FormItem name="scope" :label="label('scope', '范围')" :colon="false">
        <Select :value="scope" :options="scopeOptions" :disabled="disabled || composing" class="search-scope" @update:value="emit('update:scope', $event as DocumentSearchScope)" />
      </FormItem>
      <Button size="small" :disabled="!matches.length || composing" @click="resultsOpen = !resultsOpen">{{ label('results', '结果列表') }}</Button>
      <Button v-if="busy" size="small" @click="emit('cancel')">{{ label('cancel', '取消查找') }}{{ progress === undefined ? '' : ` ${Math.round(progress * 100)}%` }}</Button>
      <Button v-if="!replaceRevealed" size="small" :disabled="revealDisabled || disabled || composing" @click="emit('revealReplace')">{{ label('replace', 'Replace') }}</Button>
      <Tooltip :title="label('close', 'Close find')"><Button type="text" size="small" :disabled="composing" :aria-label="label('close', 'Close find')" @click="emit('close')"><X :size="14" /></Button></Tooltip>
    </div>
    <div v-if="replaceRevealed" class="replace-row">
      <FormItem name="replacement" :label="label('replace-placeholder', 'Replace with')" :colon="false" class="search-text-field">
        <Input :value="replacement" data-document-replace-input variant="borderless" :disabled="disabled" :placeholder="label('replace-placeholder', 'Replace with')" :aria-label="label('replace-placeholder', 'Replace with')"
          @update:value="emit('update:replacement', $event)" @compositionstart="setComposing('replacement', true)" @compositionend="setComposing('replacement', false)" />
      </FormItem>
      <Button size="small" :disabled="disabled || busy || composing || !canReplaceCurrent" @click="emit('replace')">{{ label('replace', 'Replace') }}</Button>
      <Button size="small" :disabled="disabled || busy || composing || !canReplaceAll" @click="emit('replaceAll')">{{ label('replace-all', 'Replace all') }}</Button>
      <FormItem name="caseSensitive"><Checkbox :checked="caseSensitive" :disabled="disabled || composing" @update:checked="emit('update:caseSensitive', $event)">{{ label('case-sensitive', 'Match case') }}</Checkbox></FormItem>
      <FormItem name="wholeWord"><Checkbox :checked="wholeWord" :disabled="disabled || composing" @update:checked="emit('update:wholeWord', $event)">{{ label('whole-word', 'Whole words') }}</Checkbox></FormItem>
      <FormItem name="inSelection"><Checkbox :checked="inSelection" :disabled="disabled || composing || !inSelection && !selectionAvailable" @update:checked="emit('update:inSelection', $event)">{{ label('selection-only', 'Selection only') }}</Checkbox></FormItem>
    </div>
    <Alert v-if="error" type="error" show-icon :title="error" />
    <Alert v-else-if="status" type="info" show-icon :title="status" />
    <Alert v-else-if="result" :type="result.failure ? 'warning' : 'success'" show-icon :title="`${label('replaced', '已替换')} ${result.success} · ${label('skipped', '未替换')} ${result.failure}`" />
    <div v-if="resultsOpen" class="search-results" role="list" :aria-label="label('results', '结果列表')">
      <Tooltip v-for="match in visibleMatches" :key="match.key" :title="match.reason">
        <Button block :type="matches[selectedIndex]?.key === match.key ? 'primary' : 'text'" class="search-result" :disabled="disabled || busy || composing"
          role="listitem" @mousedown.prevent @click="emit('select', match)">
          <span class="search-result-location">{{ location(match) }} <Tag v-if="!match.replaceable">{{ label('readonly', '只读') }}</Tag></span>
          <span class="search-result-preview">{{ match.preview }}</span>
        </Button>
      </Tooltip>
      <Pagination v-model:current="page" :total="matches.length" :page-size="pageSize" :show-size-changer="false" size="small" :disabled="disabled || busy || composing" />
    </div>
  </Form>
</template>

<style scoped>
.find-replace-toolbar { display: flex; flex-direction: column; gap: 4px; padding: 6px 10px; border-top: 1px solid; }
.find-row, .replace-row { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
.search-text-field { flex: 1 1 180px; min-width: 180px; }
.search-scope { min-width: 132px; }
.match-count { min-width: 66px; text-align: center; font-variant-numeric: tabular-nums; }
.find-replace-toolbar :deep(.ant-form-item) { margin: 0; }
.find-replace-toolbar :deep(.ant-form-item-label) { overflow: hidden; width: 1px; height: 1px; position: absolute; clip-path: inset(50%); }
.search-results { max-height: 300px; overflow: auto; padding-block: 4px; }
.search-result { height: auto; justify-content: start; padding: 5px 8px; text-align: start; }
.search-result :deep(.ant-btn-content) { min-width: 0; display: flex; flex-direction: column; align-items: start; gap: 2px; }
.search-result-location { font-size: 11px; opacity: .75; }
.search-result-preview { max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: pre; }
</style>
