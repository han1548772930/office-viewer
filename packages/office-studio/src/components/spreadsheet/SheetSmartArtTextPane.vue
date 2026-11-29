<script setup lang="ts">
import { computed, nextTick, onScopeDispose, ref, watch } from 'vue'
import { FormItem, Input } from 'antdv-next'
import type { SheetSmartArtData } from '../../domain/sheet-shapes.ts'
import type { SheetSmartArtOperation } from '../../features/sheet-shapes/sheet-smart-art.ts'
import { editSheetShapeText } from '../../features/sheet-shapes/sheet-shape-text-edit.ts'
import { sheetSmartArtNodeCapabilities } from '../../features/sheet-shapes/sheet-smart-art-capabilities.ts'
const props = defineProps<{ data: SheetSmartArtData; disabled?: boolean; selected?: string; userId?:string }>()
const emit = defineEmits<{ (event: 'operation', operation: SheetSmartArtOperation): void; (event: 'select', id: string): void; (event: 'composing', value: boolean): void }>()
const root = ref<HTMLElement>(), drafts = ref<Record<string, string>>({}), composing = ref<string>(), rows = computed(() => { const result: Array<{ id: string; depth: number }> = []; const visit = (id: string, depth: number) => { result.push({ id, depth }); props.data.nodes[id]!.childIds.forEach(child => visit(child, depth + 1)) }; props.data.rootNodeIds.forEach(id => visit(id, 0)); return result })
const pendingBlur = new Set<string>()
let pendingFocus: string | undefined, focusGeneration = 0, disposed = false
watch(() => props.data, data => { if (composing.value) { composing.value = undefined; emit('composing', false) }; drafts.value = Object.fromEntries(Object.values(data.nodes).map(node => [node.id, node.text.text])) }, { immediate: true })
function focus(id?: string) {
  if (!id) return
  const generation = ++focusGeneration; pendingFocus = id; emit('select', id)
  void nextTick(() => {
    if (disposed || generation !== focusGeneration || props.disabled || !props.data.nodes[id]) return
    const row = [...root.value?.querySelectorAll<HTMLElement>('[data-smart-node]') ?? []].find(row => row.dataset.smartNode === id)
    if (row) { row.querySelector<HTMLTextAreaElement>('textarea')?.focus(); pendingFocus = undefined }
  })
}
watch([() => props.data, () => props.disabled], () => { if (pendingFocus && props.data.nodes[pendingFocus] && !props.disabled) focus(pendingFocus) })
function commit(id: string) { if (props.disabled || composing.value || !props.data.nodes[id] || drafts.value[id] === props.data.nodes[id]!.text.text || drafts.value[id] === undefined) return; pendingBlur.delete(id); emit('operation', { kind: 'nodeText', nodeId: id, text: drafts.value[id]! }) }
function blur(id: string) { if (composing.value === id) pendingBlur.add(id); else commit(id) }
function keydown(id: string, event: KeyboardEvent) {
  if (props.disabled || composing.value || event.isComposing || event.keyCode === 229 || event.ctrlKey || event.metaKey || event.altKey || !(event.target instanceof HTMLTextAreaElement)) return
  const node = props.data.nodes[id]!, target = event.target, text = drafts.value[id] ?? node.text.text, rowIndex = rows.value.findIndex(row => row.id === id), atStart = target.selectionStart === 0 && target.selectionEnd === 0, atEnd = target.selectionStart === text.length && target.selectionEnd === text.length
  const capabilities = sheetSmartArtNodeCapabilities(props.data, id)
  if (event.key === 'Enter' && !event.shiftKey && capabilities.canAddAfter) {
    event.preventDefault(); event.stopPropagation()
    const start = target.selectionStart, end = target.selectionEnd, nextId = crypto.randomUUID(), first = text.slice(0, start), second = text.slice(end), newNode = { ...node, id: nextId, childIds: [], text: editSheetShapeText(node.text, second,props.userId) }; delete newNode.parentId
    emit('operation', { kind: 'batch', operations: [{ kind: 'nodeText', nodeId: id, text: first }, { kind: 'insert', input: { node: newNode, targetNodeId: id, position: 'after' } }] }); focus(nextId)
  } else if (event.key === 'Tab') {
    const allowed = event.shiftKey ? capabilities.canPromote : capabilities.canDemote
    if (allowed) { event.preventDefault(); event.stopPropagation(); const edits: SheetSmartArtOperation[] = text === node.text.text ? [] : [{ kind: 'nodeText', nodeId: id, text }]; edits.push({ kind: event.shiftKey ? 'promote' : 'demote', nodeId: id }); emit('operation', { kind: 'batch', operations: edits }); focus(id) }
  } else if (event.key === 'Backspace' && !text && !node.childIds.length && rows.value.length > 1) {
    event.preventDefault(); event.stopPropagation(); emit('operation', { kind: 'delete', nodeId: id }); focus(rows.value[rowIndex - 1]?.id ?? rows.value[rowIndex + 1]?.id)
  } else if (event.key === 'ArrowUp' && atStart && rowIndex > 0 || event.key === 'ArrowDown' && atEnd && rowIndex < rows.value.length - 1) { event.preventDefault(); event.stopPropagation(); commit(id); focus(rows.value[rowIndex + (event.key === 'ArrowUp' ? -1 : 1)]?.id) }
}
function composition(id: string, value: boolean) {
  composing.value = value ? id : undefined; emit('composing', value)
  if (!value && pendingBlur.has(id)) { const data = props.data; void nextTick(() => { if (!disposed && props.data === data && !composing.value) commit(id) }) }
}
onScopeDispose(() => { disposed = true; focusGeneration++; if (composing.value) emit('composing', false) })
</script>
<template>
  <div ref="root" class="smart-art-text-pane" aria-label="SmartArt 文字窗格">
    <FormItem v-for="row in rows" :key="row.id" :data-smart-node="row.id" :style="{paddingInlineStart:`${row.depth*14}px`}" :class="{'smart-art-selected':selected===row.id}">
      <Input.TextArea v-model:value="drafts[row.id]" :auto-size="{minRows:1,maxRows:8}" :disabled="disabled" :aria-label="`${data.nodes[row.id]?.role==='assistant'?'助理':'节点'} ${row.id}`" @focus="emit('select',row.id)" @blur="blur(row.id)" @keydown="event=>keydown(row.id,event)" @compositionstart="composition(row.id,true)" @compositionend="composition(row.id,false)" />
    </FormItem>
  </div>
</template>
<style scoped>
.smart-art-text-pane { max-height: min(360px,45vh); overflow: auto; }
.smart-art-text-pane :deep(.ant-form-item) { margin-bottom: 5px; }
.smart-art-selected :deep(textarea) { font-weight: 500; }
</style>
