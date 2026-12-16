<script setup lang="ts">
import { Checkbox, FormItem, Input, theme, type InputRef } from 'antdv-next'
import { computed, onMounted, ref, watch } from 'vue'
import type { DataPanelValue } from '../../features/sheet-sort-filter/sheet-data-panel-state.ts'

const props = defineProps<{
  items: DataPanelValue[]; selected: ReadonlySet<string>; search: string; counts: { selected: number; total: number }
  selection: { all: boolean; partial: boolean }; disabled: boolean
}>()
const emit = defineEmits<{ search: [value: string]; select: [value: boolean]; toggle: [key: string] }>()
const { token } = theme.useToken()
const list = ref<HTMLElement>()
const searchInput = ref<InputRef>()
function focusSearch(): void {
  const dialog = list.value?.closest('[role="dialog"]')
  if (!dialog || props.disabled) return
  const active = dialog.ownerDocument.activeElement
  // A delayed modal transition must not steal focus from another field.
  if (active && dialog.contains(active) && active.matches('input, textarea, button, [contenteditable="true"]')) return
  searchInput.value?.focus({ preventScroll: true })
}
onMounted(focusSearch)
defineExpose({ focusSearch })
// Keep the previous page size as a render chunk. Selection always spans the complete search result.
const chunk = 20
const limit = ref(chunk)
const rendered = computed(() => props.items.slice(0, limit.value))
watch(() => props.items, () => {
  limit.value = chunk
  if (list.value) list.value.scrollTop = 0
})
function extendList(): void {
  const node = list.value
  if (node && limit.value < props.items.length && node.scrollHeight - node.scrollTop <= node.clientHeight * 2) limit.value += chunk
}
</script>

<template>
  <FormItem>
    <Input ref="searchInput" :value="search" aria-label="搜索筛选值" placeholder="使用空格分隔关键字" @update:value="value => emit('search', value)" />
  </FormItem>
  <div ref="list" class="table-members" role="group" aria-label="表格筛选成员" @scroll.passive="extendList" @focusin="extendList">
    <Checkbox :checked="selection.all" :indeterminate="selection.partial" :disabled="disabled || !items.length"
      aria-label="全选" @change="emit('select', !selection.all)">
      <span>全选</span><span class="member-count" aria-live="polite">({{ counts.selected }}/{{ search ? items.length : counts.total }})</span>
    </Checkbox>
    <Checkbox v-for="item in rendered" :key="item.key" :checked="selected.has(item.key)" :disabled="disabled"
      :aria-label="item.label" @change="emit('toggle', item.key)">
      <span class="member-label" :title="item.label">{{ item.label }}</span><span class="member-count" aria-hidden="true">({{ item.count }})</span>
    </Checkbox>
  </div>
</template>

<style scoped>
.table-members { display: flex; flex-direction: column; box-sizing: border-box; height: 180px; min-width: 0; padding: 6px 8px; overflow-y: auto; border: 1px solid v-bind('token.colorBorder'); border-radius: 6px; }
.table-members :deep(.ant-checkbox-wrapper) { flex: none; align-items: center; min-width: 0; margin-inline-start: 0; padding: 4px 8px; line-height: 20px; }
.table-members :deep(.ant-checkbox-wrapper > span:last-child) { display: flex; align-items: center; justify-content: space-between; flex: 1; min-width: 0; }
.member-label { overflow: hidden; white-space: nowrap; text-overflow: ellipsis; }
.member-count { flex: none; margin-inline-start: 4px; color: v-bind('token.colorTextSecondary'); }
</style>
