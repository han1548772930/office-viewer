<script setup lang="ts">
import { computed, ref } from 'vue'
import { Button, Checkbox, Drawer, Empty, Form, FormItem, Input, Select, Space } from 'antdv-next'
import type { SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
const props = defineProps<{ open: boolean; shapes: readonly SheetDrawingShapeDTO[]; selected: readonly SheetDrawingRef[]; disabled?: boolean }>()
const emit = defineEmits<{ (event: 'close'): void; (event: 'select', ref: SheetDrawingRef, additive: boolean): void; (event: 'patch', id: string, patch: SheetShapePatch): void; (event: 'arrange', id: string, type: 'forward' | 'backward'): void; (event: 'closed'): void }>()
const query = ref(''), filter = ref<'all' | 'hidden' | 'locked'>('all')
const entries = computed(() => [...props.shapes].reverse().filter(shape => (filter.value === 'all' || filter.value === 'hidden' && shape.visible === false || filter.value === 'locked' && shape.selectable === false) && `${shape.name ?? ''} ${shape.description ?? ''}`.toLowerCase().includes(query.value.toLowerCase())))
</script>
<template>
  <Drawer :open="open" title="对象列表" :width="360" :mask="false" :after-open-change="(shown: boolean) => { if (!shown) emit('closed') }" @close="emit('close')">
    <Form layout="vertical" :disabled="disabled">
      <FormItem label="查找对象"><Input v-model:value="query" allow-clear placeholder="搜索名称或替代文字" /></FormItem>
      <FormItem label="筛选"><Select v-model:value="filter" :options="[{value:'all',label:'全部形状'},{value:'hidden',label:'隐藏形状'},{value:'locked',label:'不可选择形状'}]" /></FormItem>
      <Empty v-if="!entries.length" description="没有匹配的形状" />
      <section v-for="shape in entries" :key="shape.id" class="shape-object-item">
        <Button block :type="selected.some(ref => ref.kind === 'shape' && ref.id === shape.id) ? 'primary' : 'default'" @click="event => emit('select', { kind: 'shape', id: shape.id }, event.ctrlKey || event.metaKey || event.shiftKey)">{{ shape.name || shape.id }}</Button>
        <FormItem label="名称"><Input :value="shape.name" @change="event => emit('patch', shape.id, {name:event.target.value})" /></FormItem>
        <FormItem label="替代文字"><Input.TextArea :value="shape.description" :rows="2" @change="event => emit('patch', shape.id, {description:event.target.value})" /></FormItem>
        <Space wrap><Checkbox :checked="shape.visible !== false" @change="event => emit('patch', shape.id, {visible:event.target.checked})">可见</Checkbox><Checkbox :checked="shape.selectable !== false" @change="event => emit('patch', shape.id, {selectable:event.target.checked})">可选择</Checkbox><Button size="small" @click="emit('arrange', shape.id, 'forward')">前移</Button><Button size="small" @click="emit('arrange', shape.id, 'backward')">后移</Button></Space>
      </section>
    </Form>
  </Drawer>
</template>
<style scoped>.shape-object-item { padding-block: 8px 16px; }.shape-object-item :deep(.ant-form-item) { margin-block: 8px; }</style>
