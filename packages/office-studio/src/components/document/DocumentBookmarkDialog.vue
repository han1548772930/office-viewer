<script lang="ts">
import { DocHostKind } from '../../domain/document-kinds'
export type DocumentBookmarkDialogAction =
  | { type: 'add'; name: string }
  | { type: 'rename'; id: string; name: string }
  | { type: 'move' | 'remove' | 'navigate'; id: string }
</script>

<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, Modal, RadioGroup, Select, Space, theme } from 'antdv-next'
import type { DocumentBookmark } from '../../features/document/model/document-bookmark-anchors'

const props = defineProps<{ open: boolean; items: readonly DocumentBookmark[]; editableIds: readonly string[]; initialId?: string;
  canAdd: boolean; disabled: boolean; includeHidden: boolean; error?: string; locale?: string }>()
const emit = defineEmits<{ 'update:open': [open: boolean]; 'update:includeHidden': [value: boolean]; action: [action: DocumentBookmarkDialogAction]; composing: [value: boolean]; closed: [] }>()
const { token } = theme.useToken()
const selectedId = ref<string>(), name = ref(''), sort = ref<'name' | 'position'>('name'), composing = ref(false)
const nameInput = ref<{ focus(): void }>()
const selected = computed(() => props.items.find(bookmark => bookmark.id === selectedId.value))
const editable = computed(() => !!selected.value && props.editableIds.includes(selected.value.id) && !props.disabled && !composing.value)
const entries = computed(() => {
  const items = [...props.items]
  if (sort.value === 'name') items.sort((a, b) => a.name.localeCompare(b.name, props.locale))
  return items.map(bookmark => ({ value: bookmark.id, label: `${bookmark.name}${bookmark.host ? ` · ${bookmark.host.kind === DocHostKind.Story
    ? `${bookmark.host.sectionId} / ${bookmark.host.story}` : bookmark.host.kind === DocHostKind.Note ? `${bookmark.host.noteKind} / ${bookmark.host.noteId}`
      : `${bookmark.host.noteKind} / ${bookmark.host.decoration}`}` : ''}` }))
})
watch(() => props.open, open => {
  composing.value = false
  if (!open) return
  selectedId.value = props.initialId
  name.value = props.items.find(bookmark => bookmark.id === props.initialId)?.name ?? ''
}, { immediate: true })
watch(selectedId, id => { name.value = props.items.find(bookmark => bookmark.id === id)?.name ?? '' })
watch(() => props.items, items => { if (selectedId.value && !items.some(bookmark => bookmark.id === selectedId.value)) selectedId.value = undefined })
watch(composing, value => emit('composing', value), { flush: 'sync' })
function submit(action: DocumentBookmarkDialogAction) { if (!props.disabled && !composing.value) emit('action', action) }
function close() { if (!composing.value) emit('update:open', false) }
function guardKey(event: KeyboardEvent) {
  if (composing.value || event.isComposing || event.keyCode === 229) { event.stopPropagation(); if (event.key === 'Escape') event.preventDefault() }
}
</script>

<template>
  <Modal :open="open" title="书签" :width="520" :footer="null" :focus-trigger-after-close="false" destroy-on-hidden
    :keyboard="!composing" :closable="{ afterClose: () => emit('closed'), disabled: composing }" :mask="{ closable: !composing }"
    :after-open-change="value => { if (value && open && !disabled) nameInput?.focus() }" @cancel="close">
    <Form layout="vertical" :disabled="disabled" data-document-bookmark-dialog :style="{ color: token.colorText }"
      @submit.prevent @keydown.capture="guardKey" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="书签名称"><Input ref="nameInput" v-model:value="name" :max-length="256" allow-clear aria-label="书签名称" data-document-bookmark-name /></FormItem>
      <FormItem label="已有书签"><Select v-model:value="selectedId" :options="entries" show-search option-filter-prop="label" allow-clear
        aria-label="已有书签" placeholder="选择书签" /></FormItem>
      <FormItem label="排序"><RadioGroup v-model:value="sort" :options="[{ value: 'name', label: '名称' }, { value: 'position', label: '文档位置' }]" /></FormItem>
      <FormItem><Checkbox :checked="includeHidden" @update:checked="value => emit('update:includeHidden', value)">显示隐藏书签</Checkbox></FormItem>
      <Alert v-if="error" :title="error" type="error" show-icon role="alert" />
      <Space wrap class="bookmark-actions">
        <Button type="primary" :disabled="!canAdd || disabled || composing || !name" @click="submit({ type: 'add', name })">添加</Button>
        <Button :disabled="!editable || !name || name === selected?.name" @click="selected && submit({ type: 'rename', id: selected.id, name })">改名</Button>
        <Button :disabled="!editable || !canAdd" @click="selected && submit({ type: 'move', id: selected.id })">移到当前选区</Button>
        <Button danger :disabled="!editable" @click="selected && submit({ type: 'remove', id: selected.id })">删除</Button>
        <Button :disabled="!selected || disabled || composing" @click="selected && submit({ type: 'navigate', id: selected.id })">定位</Button>
        <Button :disabled="composing" @click="close">关闭</Button>
      </Space>
    </Form>
  </Modal>
</template>

<style scoped>
.bookmark-actions { margin-top: 16px; }
</style>
