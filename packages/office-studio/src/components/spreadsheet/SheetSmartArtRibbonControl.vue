<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Button, Form, FormItem, Select, Space } from 'antdv-next'
import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import type { SheetSmartArtOperation, SheetSmartArtPosition } from '../../features/sheet-shapes/sheet-smart-art.ts'
import { SHEET_SHAPE_COMMANDS } from '../../api/sheet-shape-commands.ts'
import { SHEET_SMART_ART_CATALOG, SHEET_SMART_ART_CATEGORIES, SHEET_SMART_ART_GALLERY } from '../../features/sheet-shapes/sheet-smart-art-catalog.ts'
import { SHEET_SMART_ART_COLOR_STYLES, SHEET_SMART_ART_QUICK_STYLES } from '../../features/sheet-shapes/sheet-smart-art-styles.ts'
const props = defineProps<{ shape?: ShapeRenderInput; mode: 'create' | 'layout' | 'style' | 'reset'; disabled?: boolean; commandIds?: { smartArt: string; convertSmartArt: string; editText: string }; documentHost?: boolean }>()
const emit = defineEmits<{ (event: 'execute', id: string, params?: unknown): void }>()
const selected = ref(''), data = computed(() => props.shape?.shapeData?.smartArt), node = computed(() => data.value?.nodes[selected.value]), commands = computed(() => props.commandIds ?? SHEET_SHAPE_COMMANDS),
  nodes = computed(() => { const result: Array<{ value: string; label: string }> = []; const visit = (id: string, level: number) => { const node = data.value!.nodes[id]!; result.push({ value: id, label: `${'　'.repeat(level)}${node.text.text || '空白节点'}` }); node.childIds.forEach(child => visit(child, level + 1)) }; data.value?.rootNodeIds.forEach(id => visit(id, 0)); return result }),
  siblings = computed(() => node.value?.parentId ? data.value!.nodes[node.value.parentId]!.childIds : data.value?.rootNodeIds ?? []), index = computed(() => siblings.value.indexOf(selected.value)),
  belowAllowed = computed(() => { const value = node.value; if (!value || !data.value?.layout.maxDepth) return !!value; let depth = 1, parent = value.parentId; while (parent) { depth++; parent = data.value.nodes[parent]?.parentId }; return depth < data.value.layout.maxDepth }),
  layouts = SHEET_SMART_ART_CATEGORIES.map(category => ({ label: category.name, options: SHEET_SMART_ART_GALLERY.filter(row => row.category === category.id).map(row => ({ value: row.galleryId, label: SHEET_SMART_ART_CATALOG.find(item => item.id === row.id)!.name })) })),
  selectedLayout = computed(() => SHEET_SMART_ART_GALLERY.find(row => row.id === data.value?.layout.id)?.galleryId)
watch(data, value => { if (!value?.nodes[selected.value]) selected.value = value?.rootNodeIds[0] ?? '' }, { immediate: true })
function operation(value: SheetSmartArtOperation) { if (!props.disabled && props.shape) emit('execute', commands.value.smartArt, { shapeId: props.shape.id, ...(props.documentHost ? { operation: value } : { smartArtOperations: [value] }) }) }
function insert(position: SheetSmartArtPosition) { operation({ kind: 'insert', input: { node: { id: crypto.randomUUID(), role: position === 'assistant' ? 'assistant' : 'node', childIds: [], text: { text: '文字' } }, ...(node.value ? { targetNodeId: node.value.id } : {}), position } }) }
function move(offset: number) { const targetNodeId = siblings.value[index.value + offset]; if (node.value && targetNodeId) operation({ kind: 'move', input: { nodeId: node.value.id, targetNodeId, position: offset < 0 ? 'before' : 'after' } }) }
</script>
<template>
  <Form layout="inline" :disabled="disabled" class="smart-art-ribbon-control">
    <template v-if="mode==='create'">
      <FormItem><Select v-model:value="selected" :options="nodes" aria-label="SmartArt 当前节点" /></FormItem>
      <Space direction="vertical" :size="0"><Space :size="2"><Button size="small" :disabled="data?.layout.supportsAddAfter===false" @click="insert('after')">添加形状</Button><Button size="small" :disabled="!belowAllowed" @click="insert('below')">添加下级</Button><Button size="small" :disabled="!node||!data?.layout.supportsAssistant" @click="insert('assistant')">添加助理</Button><Button size="small" :disabled="!node" @click="()=>{if(node)operation({kind:'delete',nodeId:node.id})}">删除</Button></Space><Space :size="2"><Button size="small" :disabled="!node?.parentId" @click="()=>{if(node)operation({kind:'promote',nodeId:node.id})}">提升</Button><Button size="small" :disabled="index<=0||!belowAllowed" @click="()=>{if(node)operation({kind:'demote',nodeId:node.id})}">降低</Button><Button size="small" :disabled="index<=0" @click="move(-1)">上移</Button><Button size="small" :disabled="index<0||index>=siblings.length-1" @click="move(1)">下移</Button></Space></Space>
      <Space direction="vertical" :size="0"><Button size="small" @click="operation({kind:'direction',direction:data?.direction==='rtl'?'ltr':'rtl'})">切换方向</Button><Button size="small" @click="emit('execute',commands.editText,{shapeId:shape?.id})">文字窗格</Button></Space>
    </template>
    <FormItem v-else-if="mode==='layout'" label="布局"><Select :value="selectedLayout" show-search option-filter-prop="label" :options="layouts" @change="value=>{const row=SHEET_SMART_ART_GALLERY.find(row=>row.galleryId===value);if(row)operation({kind:'layout',id:row.id,category:row.category})}" /></FormItem>
    <Space v-else-if="mode==='style'" direction="vertical" :size="0"><FormItem label="颜色"><Select :value="data?.colorStyleId" :options="SHEET_SMART_ART_COLOR_STYLES.map(row=>({value:row.id,label:row.key}))" @change="id=>operation({kind:'colorStyle',id})" /></FormItem><FormItem label="样式"><Select :value="data?.quickStyleId" :options="SHEET_SMART_ART_QUICK_STYLES.map(row=>({value:row.id,label:row.preview}))" @change="id=>operation({kind:'quickStyle',id})" /></FormItem></Space>
    <Space v-else direction="vertical" :size="0"><Button size="small" @click="operation({kind:'reset'})">重置图形</Button><Button size="small" @click="emit('execute',commands.convertSmartArt,{shapeId:shape?.id})">转换为形状</Button></Space>
  </Form>
</template>
<style scoped>
.smart-art-ribbon-control { display:flex; align-items:center; gap:4px; padding:2px; }
.smart-art-ribbon-control :deep(.ant-form-item) { margin:0; }
.smart-art-ribbon-control :deep(.ant-select) { width:135px; }
</style>
