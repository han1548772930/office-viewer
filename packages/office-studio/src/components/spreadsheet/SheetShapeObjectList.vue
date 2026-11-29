<script setup lang="ts">
import { computed, ref } from 'vue'
import { Alert, Button, Checkbox, Drawer, Empty, Form, FormItem, Input, Select, Space } from 'antdv-next'
import type { SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
import type { SheetDrawingObjectEntry, SheetDrawingPropertiesPatch } from '../../features/sheet-drawings/sheet-drawing-properties.ts'
const props = defineProps<{ open: boolean; shapes?: readonly SheetDrawingShapeDTO[]; objects?: readonly SheetDrawingObjectEntry[]; selected: readonly SheetDrawingRef[]; disabled?: boolean; error?:string }>()
const emit = defineEmits<{ (event: 'close'): void; (event: 'select', ref: SheetDrawingRef, additive: boolean): void; (event: 'patch', id: string, patch: SheetShapePatch): void; (event: 'object-patch', ref: SheetDrawingRef, patch: SheetDrawingPropertiesPatch): void; (event: 'arrange', id: string, type: 'forward' | 'backward'): void; (event: 'object-arrange', ref: SheetDrawingRef, type: 'forward' | 'backward'): void; (event: 'closed'): void }>()
const query = ref(''), filter = ref<'all' | 'hidden' | 'locked'>('all')
const entries = computed<readonly SheetDrawingObjectEntry[]>(() => (props.objects ?? [...props.shapes ?? []].reverse().map(shape => ({ ...shape, ref: {kind:'shape' as const,id:shape.id},depth:0,available:true,label:'形状' }))).filter(shape => (filter.value === 'all' || filter.value === 'hidden' && shape.visible === false || filter.value === 'locked' && shape.selectable === false) && `${shape.name ?? ''} ${shape.description ?? ''} ${shape.label}`.toLowerCase().includes(query.value.toLowerCase())))
function patch(entry:SheetDrawingObjectEntry,value:SheetDrawingPropertiesPatch){if(props.objects)emit('object-patch',entry.ref,value);else if(entry.ref.kind==='shape')emit('patch',entry.ref.id,value as SheetShapePatch)}
function arrange(entry:SheetDrawingObjectEntry,value:'forward'|'backward'){if(props.objects)emit('object-arrange',entry.ref,value);else emit('arrange',entry.ref.id,value)}
</script>
<template>
  <Drawer :open="open" title="对象列表" :width="360" :mask="false" :after-open-change="(shown: boolean) => { if (!shown) emit('closed') }" @close="emit('close')">
    <Alert v-if="error" type="error" :message="error" show-icon />
    <Form layout="vertical" :disabled="disabled">
      <FormItem label="查找对象"><Input v-model:value="query" allow-clear placeholder="搜索名称或替代文字" /></FormItem>
      <FormItem label="筛选"><Select v-model:value="filter" :options="[{value:'all',label:'全部对象'},{value:'hidden',label:'隐藏对象'},{value:'locked',label:'不可选择对象'}]" /></FormItem>
      <Empty v-if="!entries.length" description="没有匹配的对象" />
      <section v-for="shape in entries" :key="`${shape.ref.kind}:${shape.ref.id}`" class="shape-object-item" :style="{paddingInlineStart:`${shape.depth*14}px`}">
        <Button block :type="selected.some(ref => ref.kind === shape.ref.kind && ref.id === shape.ref.id) ? 'primary' : 'default'" @click="event => emit('select', shape.ref, event.ctrlKey || event.metaKey || event.shiftKey)">{{ shape.label }} · {{ shape.name || shape.ref.id }}</Button>
        <FormItem label="名称"><Input :value="shape.name" @change="event => patch(shape, {name:event.target.value??''})" /></FormItem>
        <FormItem label="替代文字"><Input.TextArea :value="shape.description" :rows="2" @change="event => patch(shape, {description:event.target.value??''})" /></FormItem>
        <Space wrap><Checkbox :checked="shape.visible !== false" @change="event => patch(shape, {visible:event.target.checked})">可见</Checkbox><Checkbox :checked="shape.selectable !== false" @change="event => patch(shape, {selectable:event.target.checked})">可选择</Checkbox><Button size="small" @click="arrange(shape,'forward')">前移</Button><Button size="small" @click="arrange(shape,'backward')">后移</Button></Space>
      </section>
    </Form>
  </Drawer>
</template>
<style scoped>.shape-object-item { padding-block: 8px 16px; }.shape-object-item :deep(.ant-form-item) { margin-block: 8px; }</style>
