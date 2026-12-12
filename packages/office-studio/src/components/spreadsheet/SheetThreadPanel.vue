<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Button, Drawer, Form, FormItem, Select } from 'antdv-next'
import { sheetThreadPanelRows, type SheetThreadRow, type SheetThreadScope, type SheetThreadStatus } from '../../features/sheet-workbench/sheet-thread-panel.ts'
import { sheetThreadPanelLocales } from '../../i18n/sheets/locales/thread-panel.ts'

const props = defineProps<{ open: boolean; activeSheetId: string; userId: string; locale: string; title: string;
  rows: readonly SheetThreadRow[]; canAdd: boolean }>()
const emit = defineEmits<{ add: []; close: []; select: [sheetId: string, rootId: string]; hover: [target?: { sheetId: string; rootId: string }] }>()
const scope = ref<SheetThreadScope>('all'), status = ref<SheetThreadStatus>('all')
const labels = computed(() => sheetThreadPanelLocales[props.locale] ?? sheetThreadPanelLocales['en-US']!)
const scopeOptions = computed(() => (['current', 'all'] as const).map(value => ({ value, label: labels.value.sheet[value] })))
const statusOptions = computed(() => (['all', 'resolved', 'unsolved', 'concern_me'] as const).map(value => ({ value,
  label: labels.value.status[value === 'concern_me' ? 'concernMe' : value] })))
const visible = computed(() => sheetThreadPanelRows(props.rows, scope.value, status.value, props.activeSheetId, props.userId))
function reset() { scope.value = 'all'; status.value = 'all' }
watch([scope, status, () => props.activeSheetId, () => props.open, () => props.userId], () => {
  hover()
  if (!props.open) reset()
})
const hovered = ref<{ sheetId: string; rootId: string }>()
function hover(row?: SheetThreadRow) {
  hovered.value = row ? { sheetId: row.sheetId, rootId: row.thread.root.id } : undefined
  emit('hover', hovered.value)
}
watch(visible, rows => {
  const target = hovered.value
  if (target && !rows.some(row => row.sheetId === target.sheetId && row.thread.root.id === target.rootId && !row.thread.resolved)) hover()
})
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
      <Button v-else :disabled="!canAdd" @click="emit('add')">{{ labels.panel.addComment }}</Button>
    </div>
    <template v-else>
      <Button :disabled="!canAdd" @click="emit('add')">{{ labels.panel.addComment }}</Button>
      <ul class="thread-rows">
        <li v-for="(row, index) in visible" :key="JSON.stringify([row.sheetId, row.thread.root.id])"
          @pointerenter="hover(row)" @pointerleave="hover()" @focusin="hover(row)" @focusout="hover()">
          <h4 v-if="row.thread.resolved && !visible[index - 1]?.thread.resolved">{{ labels.panel.solved }}</h4>
          <Button type="link" @click="emit('select', row.sheetId, row.thread.root.id)">{{ row.sheetName }}!{{ row.key }}</Button>
          <p><strong>{{ row.thread.root.author.displayName }}</strong> {{ row.thread.root.text }}</p>
          <p v-for="reply in row.thread.replies" :key="reply.id" class="thread-reply"><strong>{{ reply.author.displayName }}</strong> {{ reply.text }}</p>
        </li>
      </ul>
    </template>
  </Drawer>
</template>

<style scoped>
.thread-filters { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
.thread-filters :deep(.ant-form-item) { margin-bottom: 12px; min-width: 0; }
.thread-empty { text-align: center; }
.thread-rows { margin: 0; padding: 0; list-style: none; }
.thread-rows li { padding: 8px 0; }
.thread-rows p { margin: 4px 0; white-space: pre-wrap; overflow-wrap: anywhere; }
.thread-rows .thread-reply { margin-inline-start: 16px; }
</style>
