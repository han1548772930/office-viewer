<script setup lang="ts">
import { computed, h, nextTick, onScopeDispose, ref, watch } from 'vue'
import { Button, Listy, theme, type ListyRef } from 'antdv-next'
import type { SheetFindMatch } from '../../features/sheet-find-replace/sheet-find-replace.ts'

const props = defineProps<{
  matches: SheetFindMatch[]
  label: string
  activeSheetId: string
  activeKey: string
  describe(match: SheetFindMatch): { address: string; text: string }
}>()
const emit = defineEmits<{ locate: [index: number, match: SheetFindMatch] }>()
const list = ref<ListyRef>(), root = ref<HTMLElement>(), focused = ref(0)
const { token } = theme.useToken()
const rowHeight = computed(() => token.value.controlHeightSM + 7)
const height = computed(() => Math.min(8, props.matches.length) * rowHeight.value)
let sequence = 0

function rowKey(item: SheetFindMatch): string { return JSON.stringify([item.sheetId, item.key]) }

function render(item: SheetFindMatch, index: number) {
  const { address, text } = props.describe(item)
  const selected = item.sheetId === props.activeSheetId && item.key === props.activeKey
  return h(Button, {
    type: 'text', block: true, size: 'small', title: text, class: 'sheet-find-result',
    'aria-label': [address, text].filter(Boolean).join(' '), 'aria-current': selected ? 'true' : undefined,
    'data-find-index': String(index), tabIndex: index === focused.value ? 0 : -1,
    onFocus: () => { focused.value = index },
    onClick: () => { if (props.matches[index] === item) emit('locate', index, item) },
  }, () => [h('strong', address), h('span', text)])
}

async function focusResult(index: number): Promise<void> {
  const source = props.matches, item = source[index], current = ++sequence
  if (!item || !list.value) return
  focused.value = index
  list.value.scrollTo({ key: rowKey(item), align: 'auto' })
  await nextTick()
  for (let frame = 0; frame < 3; frame++) {
    if (sequence !== current || props.matches !== source) return
    const button = root.value?.querySelector<HTMLButtonElement>(`[data-find-index="${index}"]`)
    if (button) { button.focus({ preventScroll: true }); return }
    await new Promise<void>(resolve => requestAnimationFrame(() => resolve()))
  }
}

function keydown(event: KeyboardEvent): void {
  if (event.isComposing || event.keyCode === 229 || !(event.target instanceof HTMLElement)) return
  const button = event.target.closest<HTMLElement>('[data-find-index]')
  if (!button) return
  const index = Number(button.dataset.findIndex), last = props.matches.length - 1
  const next = event.key === 'Home' ? 0 : event.key === 'End' ? last
    : event.key === 'ArrowUp' ? Math.max(0, index - 1)
    : event.key === 'ArrowDown' ? Math.min(last, index + 1) : undefined
  if (next === undefined) return
  event.preventDefault()
  void focusResult(next)
}

watch(() => props.matches, () => { sequence++; focused.value = 0 })
onScopeDispose(() => { sequence++ })
defineExpose({ focus: () => focusResult(0) })
</script>

<template>
  <section ref="root" class="sheet-find-results" :aria-label="label"
    :style="{ '--find-result-row': `${rowHeight}px`, '--find-result-border': token.colorBorderSecondary }" @keydown="keydown">
    <Listy ref="list" :items="matches" :row-key="rowKey" :height="height" :virtual="true" :item-render="render" />
  </section>
</template>

<style scoped>
.sheet-find-results { width: 100%; max-width: 100%; overflow: hidden; border-top: 1px solid var(--find-result-border); }
.sheet-find-results :deep(.sheet-find-result) { display: flex; justify-content: flex-start; gap: 12px; width: 100%; height: var(--find-result-row); }
.sheet-find-results :deep(.sheet-find-result strong) { flex: none; }
.sheet-find-results :deep(.sheet-find-result span) { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
</style>
