<script setup lang="ts">
import SheetThreadMessageText from './SheetThreadMessageText.vue'
import { computed, onBeforeUnmount, onDeactivated, ref, watch } from 'vue'
import { Button, Drawer, Form, FormItem, Select, theme } from 'antdv-next'
import { sheetThreadPanelRows, sheetThreadTargetRow, type SheetThreadTarget, type SheetThreadRow, type SheetThreadScope, type SheetThreadStatus } from '../../features/sheet-workbench/sheet-thread-panel.ts'
import { sheetThreadPanelLocales } from '../../i18n/sheets/locales/thread-panel.ts'

const props = defineProps<{ open: boolean; activeSheetId: string; userId: string; locale: string; title: string;
  rows: readonly SheetThreadRow[]; canAdd: boolean; activeThread?: SheetThreadTarget & { fromPanel?: boolean } }>()
const emit = defineEmits<{ add: []; close: []; select: [sheetId: string, rootId: string]; hover: [target?: SheetThreadTarget] }>()
const scope = ref<SheetThreadScope>('all'), status = ref<SheetThreadStatus>('all')
const labels = computed(() => sheetThreadPanelLocales[props.locale] ?? sheetThreadPanelLocales['en-US']!)
const scopeOptions = computed(() => (['current', 'all'] as const).map(value => ({ value, label: labels.value.sheet[value] })))
const statusOptions = computed(() => (['all', 'resolved', 'unsolved', 'concern_me'] as const).map(value => ({ value,
  label: labels.value.status[value === 'concern_me' ? 'concernMe' : value] })))
const visible = computed(() => sheetThreadPanelRows(props.rows, scope.value, status.value, props.activeSheetId, props.userId))
function reset() { scope.value = 'all'; status.value = 'all' }
const { token } = theme.useToken()
const list = ref<HTMLElement>()
const activeRow = computed(() => props.open ? sheetThreadTargetRow(visible.value, props.activeThread) : undefined)
const pointer = ref<SheetThreadTarget>(), focus = ref<SheetThreadTarget>()
function target(row: SheetThreadRow): SheetThreadTarget { return { sheetId: row.sheetId, rootId: row.thread.root.id } }
function clearTargets() { pointer.value = undefined; focus.value = undefined }
watch([scope, status, () => props.activeSheetId, () => props.open, () => props.userId], () => {
  clearTargets()
  if (!props.open) reset()
})
watch(visible, rows => {
  if (!sheetThreadTargetRow(rows, pointer.value)) pointer.value = undefined
  if (!sheetThreadTargetRow(rows, focus.value)) focus.value = undefined
})
const marked = computed(() => {
  const row = sheetThreadTargetRow(visible.value, pointer.value ?? focus.value)
  return props.open && row && row !== activeRow.value ? row : undefined
})
watch(marked, row => emit('hover', row && target(row)))
function release() { clearTargets(); emit('hover') }
onBeforeUnmount(release)
onDeactivated(release)
watch([list, () => activeRow.value?.sheetId, () => activeRow.value?.thread.root.id, () => props.activeThread?.fromPanel], () => {
  if (activeRow.value && !props.activeThread?.fromPanel) {
    list.value?.querySelector<HTMLElement>('[aria-current="true"]')?.scrollIntoView({ block: 'center' })
  }
}, { flush: 'post' })
function select(row: SheetThreadRow) {
  if (!props.open || !visible.value.includes(row)) return
  clearTargets()
  emit('select', row.sheetId, row.thread.root.id)
}
function selectBody(row: SheetThreadRow, event: MouseEvent) {
  if (row.thread.resolved || event.defaultPrevented || event.button !== 0) return
  const node = event.currentTarget as HTMLElement
  const selection = node.ownerDocument.getSelection()
  if (selection && !selection.isCollapsed) {
    for (let index = 0; index < selection.rangeCount; index++) {
      if (selection.getRangeAt(index).intersectsNode(node)) return
    }
  }
  select(row)
}
function trackFocus(row: SheetThreadRow, event: FocusEvent) {
  if (focus.value?.sheetId !== row.sheetId || focus.value.rootId !== row.thread.root.id) return
  const card = event.currentTarget as HTMLElement, nodeType = card.ownerDocument.defaultView?.Node
  if (!nodeType || !(event.relatedTarget instanceof nodeType) || !card.contains(event.relatedTarget)) focus.value = undefined
}
function leaveCard(row: SheetThreadRow) {
  if (pointer.value?.sheetId === row.sheetId && pointer.value.rootId === row.thread.root.id) pointer.value = undefined
}
</script>

<template>
  <Drawer :title="title" :open="open" :size="360" :mask="false" @close="emit('close')">
    <Form class="thread-filters" @submit.prevent>
      <FormItem><Select v-model:value="scope" :aria-label="labels.sheet.all" :options="scopeOptions" /></FormItem>
      <FormItem><Select v-model:value="status" :aria-label="labels.status.all" :options="statusOptions" /></FormItem>
    </Form>
    <div v-if="!visible.length" class="thread-empty">
      <p>{{ labels.panel.empty }}</p>
      <Button v-if="scope !== 'all' || status !== 'all'" @click="reset">{{ labels.panel.reset }}</Button>
      <Button v-else-if="canAdd" @click="emit('add')">{{ labels.panel.addComment }}</Button>
    </div>
    <template v-else>
      <Button :disabled="!canAdd" @click="emit('add')">{{ labels.panel.addComment }}</Button>
      <ul ref="list" class="thread-rows">
        <li v-for="(row, index) in visible" :key="JSON.stringify([row.sheetId, row.thread.root.id])">
          <h4 v-if="row.thread.resolved && !visible[index - 1]?.thread.resolved">{{ labels.panel.solved }}</h4>
          <div class="thread-card" :class="{ solved: row.thread.resolved }" :aria-current="activeRow === row ? 'true' : undefined"
            @pointerenter="pointer = target(row)" @pointerleave="leaveCard(row)" @pointercancel="leaveCard(row)"
            @focusin="focus = target(row)" @focusout="trackFocus(row, $event)" @click="selectBody(row, $event)">
            <Button type="link" @click.stop="select(row)">{{ row.sheetName }}!{{ row.key }}</Button>
            <p><strong>{{ row.thread.root.author.displayName }}</strong> <SheetThreadMessageText :message="row.thread.root" /></p>
            <p v-for="reply in row.thread.replies" :key="reply.id" class="thread-reply"><strong>{{ reply.author.displayName }}</strong> <SheetThreadMessageText :message="reply" /></p>
          </div>
        </li>
      </ul>
    </template>
  </Drawer>
</template>

<style scoped>
.thread-filters { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
.thread-filters :deep(.ant-form-item) { margin-bottom: 12px; min-width: 0; }
.thread-empty { text-align: center; }
.thread-rows { display: grid; gap: 12px; margin: 12px 0 0; padding: 0; list-style: none; }
.thread-rows li { min-width: 0; }
.thread-rows h4 { margin: 0 0 12px; font-size: 12px; }
.thread-card { position: relative; padding: 16px; border: 1px solid v-bind('token.colorBorderSecondary'); border-radius: 6px; background: v-bind('token.colorBgContainer'); }
.thread-card:not(.solved):is(:hover, :focus-within, [aria-current]) { box-shadow: v-bind('token.boxShadowSecondary'); }
.thread-card[aria-current]::before { content: ''; position: absolute; inset: 0 0 auto; height: 6px; border-radius: 6px 6px 0 0; background: v-bind('token.colorWarning'); }
.thread-rows p { margin: 4px 0; white-space: pre-wrap; overflow-wrap: anywhere; }
.thread-rows .thread-reply { margin-inline-start: 16px; }
</style>
