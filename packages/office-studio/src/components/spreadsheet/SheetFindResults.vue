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
let frame: { host: Window; id: number } | undefined
function cancelFocus(): void {
  sequence++
  if (frame) frame.host.cancelAnimationFrame(frame.id)
  frame = undefined
}

function rowKey(item: SheetFindMatch): string { return JSON.stringify([item.sheetId, item.key]) }

function render(item: SheetFindMatch, index: number) {
  const { address, text } = props.describe(item)
  const selected = item.sheetId === props.activeSheetId && item.key === props.activeKey
  return h(Button, {
    type: 'text', block: true, size: 'small', title: text, class: 'sheet-find-result',
    'aria-label': [address, text].filter(Boolean).join(' '), 'aria-current': selected ? 'true' : undefined,
    'data-find-index': String(index), tabIndex: index === focused.value ? 0 : -1,
    onFocus: () => { if (props.matches[index] === item) { cancelFocus(); focused.value = index } },
    onClick: () => { if (props.matches[index] === item) emit('locate', index, item) },
  }, () => [h('strong', address), h('span', text)])
}

function focusResult(index: number): void {
  cancelFocus()
  const source = props.matches, item = source[index], current = sequence, container = root.value
  const host = container?.ownerDocument.defaultView
  if (!item || !list.value || !container || !host) return
  const previous = container.ownerDocument.activeElement
  focused.value = index
  list.value.scrollTo({ key: rowKey(item), align: 'auto' })
  function focusVisible(remaining: number): void {
    if (!container?.isConnected || !host || sequence !== current || root.value !== container
      || props.matches !== source || source[index] !== item) return
    const document = container.ownerDocument
    if (document.activeElement !== previous && document.activeElement !== document.body) return
    const button = container.querySelector<HTMLButtonElement>(`[data-find-index="${index}"]`)
    if (button) { button.focus({ preventScroll: true }); return }
    if (remaining) frame = { host, id: host.requestAnimationFrame(() => { frame = undefined; focusVisible(remaining - 1) }) }
  }
  void nextTick(() => focusVisible(2))
}

function keydown(event: KeyboardEvent): void {
  if (event.isComposing || event.keyCode === 229 || !(event.target instanceof HTMLElement)) return
  const button = event.target.closest<HTMLElement>('[data-find-index]')
  if (!button) return
  const index = frame ? focused.value : Number(button.dataset.findIndex), last = props.matches.length - 1
  const next = event.key === 'Home' ? 0 : event.key === 'End' ? last
    : event.key === 'ArrowUp' ? Math.max(0, index - 1)
    : event.key === 'ArrowDown' ? Math.min(last, index + 1) : undefined
  if (next === undefined) { cancelFocus(); return }
  event.preventDefault(); event.stopPropagation()
  focusResult(next)
}

watch(() => props.matches, () => { cancelFocus(); focused.value = 0 }, { flush: 'sync' })
onScopeDispose(cancelFocus)
defineExpose({ focus: () => focusResult(0) })
</script>

<template>
  <section ref="root" class="sheet-find-results" :aria-label="label"
    :style="{ '--find-result-row': `${rowHeight}px`, '--find-result-border': token.colorBorderSecondary }" @keydown="keydown" @pointerdown.capture="cancelFocus">
    <Listy ref="list" :items="matches" :row-key="rowKey" :height="height" :virtual="true" :item-render="render" />
  </section>
</template>

<style scoped>
.sheet-find-results { width: 100%; max-width: 100%; overflow: hidden; border-top: 1px solid var(--find-result-border); }
.sheet-find-results :deep(.sheet-find-result) { display: flex; justify-content: flex-start; gap: 12px; width: 100%; height: var(--find-result-row); }
.sheet-find-results :deep(.sheet-find-result strong) { flex: none; }
.sheet-find-results :deep(.sheet-find-result span) { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
</style>
