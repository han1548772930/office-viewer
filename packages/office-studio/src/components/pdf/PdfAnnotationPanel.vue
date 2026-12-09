<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Button, Empty, Form, FormItem, Pagination, Select, Tooltip, theme } from 'antdv-next'
import { Check, MessageSquarePlus, Pencil, RotateCcw, Trash2, X } from 'lucide-vue-next'
import { annotationThread, type PdfAnnotation } from '../../features/pdf/pdf-annotation-model.ts'
import { annotationHex, PDF_ANNOTATION_LABELS } from './pdf-annotation-tools.ts'
import { pdfStampLabel } from './pdf-stamp-tools.ts'

const props = defineProps<{ annotations: readonly PdfAnnotation[]; selected?: string; editable: boolean; resolvable: boolean }>()
const emit = defineEmits<{ select: [id: string]; edit: [annotation: PdfAnnotation]; remove: [annotation: PdfAnnotation]; reply: [annotation: PdfAnnotation];
  resolve: [annotation: PdfAnnotation]; close: [] }>()
const { token } = theme.useToken()
const SIZE = 15
const page = ref(1)
const filterId = useId()
const filter = ref('all')
const filterOptions = [{ value: 'all', label: '全部' }, { value: 'open', label: '未解决' }, { value: 'resolved', label: '已解决' }]
const filtered = computed(() => {
  if (filter.value === 'all') return props.annotations
  const completed = annotationThread(props.annotations, props.annotations.filter(item => item.resolved).map(item => item.id))
  return props.annotations.filter(item => completed.has(item.id) === (filter.value === 'resolved'))
})
const visible = computed(() => filtered.value.slice((page.value - 1) * SIZE, page.value * SIZE))
watch(() => filtered.value.length, length => { page.value = Math.max(1, Math.min(page.value, Math.ceil(length / SIZE))) })
watch(filter, () => { page.value = 1 })
watch([() => props.selected, filtered], ([id, items]) => {
  const index = items.findIndex(annotation => annotation.id === id)
  if (index >= 0) page.value = Math.floor(index / SIZE) + 1
})
</script>

<template>
  <aside class="pdf-annotation-panel" aria-label="PDF 批注">
    <header class="pdf-annotation-header">
      <span>批注</span>
      <Tooltip title="关闭批注"><Button type="text" size="small" aria-label="关闭批注" @click="emit('close')"><template #icon><X :size="15" /></template></Button></Tooltip>
    </header>
    <Form v-if="annotations.length" class="pdf-annotation-filter" layout="inline">
      <FormItem label="状态" :html-for="filterId">
        <Select :id="filterId" v-model:value="filter" :options="filterOptions" :virtual="false" size="small" />
      </FormItem>
    </Form>
    <div class="pdf-annotation-list">
      <Empty v-if="!filtered.length" :description="annotations.length ? '没有符合条件的批注' : '本页暂无批注'" />
      <article v-for="annotation in visible" :key="annotation.id" class="pdf-annotation-item" :class="{ 'is-selected': selected === annotation.id }">
        <Button type="text" block class="pdf-annotation-select" :aria-pressed="selected === annotation.id" @click="emit('select', annotation.id)">
          <span class="pdf-annotation-swatch" :style="{ background: annotationHex(annotation.color) }" aria-hidden="true" />
          <span>{{ annotation.kind === 'stamp' ? pdfStampLabel(annotation) : PDF_ANNOTATION_LABELS[annotation.kind] }}{{ annotation.parentId ? ' · 回复' : '' }}</span>
          <span v-if="annotation.resolved" class="pdf-annotation-resolved">已解决</span>
          <span v-if="annotation.author" class="pdf-annotation-author" :title="annotation.author">{{ annotation.author }}</span>
        </Button>
        <div v-if="annotation.stampDate || annotation.content" class="pdf-annotation-content">
          <time v-if="annotation.stampDate" :datetime="annotation.stampDate">{{ annotation.stampDate }}</time>
          <div v-if="annotation.content">{{ annotation.content }}</div>
        </div>
        <div v-if="editable" class="pdf-annotation-actions">
          <Tooltip title="编辑批注"><Button type="text" size="small" aria-label="编辑批注" @click="emit('edit', annotation)"><template #icon><Pencil :size="14" /></template></Button></Tooltip>
          <Tooltip v-if="annotation.kind === 'text'" title="回复便签"><Button type="text" size="small" aria-label="回复便签" @click="emit('reply', annotation)"><template #icon><MessageSquarePlus :size="14" /></template></Button></Tooltip>
          <Tooltip v-if="!annotation.parentId" :title="annotation.resolved ? '重新打开批注' : '解决批注'">
            <Button type="text" size="small" :aria-label="annotation.resolved ? '重新打开批注' : '解决批注'" :disabled="!resolvable" @click="emit('resolve', annotation)">
              <template #icon><RotateCcw v-if="annotation.resolved" :size="14" /><Check v-else :size="14" /></template>
            </Button>
          </Tooltip>
          <Tooltip title="删除批注"><Button type="text" size="small" danger aria-label="删除批注" @click="emit('remove', annotation)"><template #icon><Trash2 :size="14" /></template></Button></Tooltip>
        </div>
      </article>
    </div>
    <Pagination v-if="filtered.length > SIZE" v-model:current="page" :total="filtered.length" :page-size="SIZE" simple size="small" :show-size-changer="false" />
  </aside>
</template>

<style scoped>
.pdf-annotation-panel { display: flex; flex: 0 0 clamp(180px, 21vw, 285px); flex-direction: column; min-width: 0; min-height: 0; border-inline-start: 1px solid v-bind('token.colorBorderSecondary'); background: v-bind('token.colorBgContainer'); }
.pdf-annotation-header { display: flex; flex: 0 0 34px; align-items: center; justify-content: space-between; gap: 4px; padding-inline: 10px 6px; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.pdf-annotation-filter { padding: 6px 8px 0; }
.pdf-annotation-filter :deep(.ant-select) { min-width: 75px; }
.pdf-annotation-list { flex: 1 1 auto; padding: 6px; min-height: 0; overflow: auto; }
.pdf-annotation-item { border-bottom: 1px solid v-bind('token.colorBorderSecondary'); padding-block: 4px; }
.pdf-annotation-item.is-selected { background: v-bind('token.colorPrimaryBg'); }
.pdf-annotation-select { display: flex; justify-content: flex-start; align-items: center; gap: 5px; min-width: 0; padding-inline: 6px; height: auto; min-height: 28px; white-space: normal; }
.pdf-annotation-swatch { display: inline-block; width: 12px; height: 12px; flex: none; border-radius: 2px; border: 1px solid v-bind('token.colorBorder'); }
.pdf-annotation-author { flex: 1; min-width: 0; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; text-align: end; color: v-bind('token.colorTextSecondary'); font-size: 11px; }
.pdf-annotation-resolved { color: v-bind('token.colorSuccessText'); font-size: 11px; }
.pdf-annotation-content { padding: 6px; font-size: 12px; white-space: pre-wrap; overflow-wrap: anywhere; }
.pdf-annotation-actions { display: flex; justify-content: flex-end; gap: 1px; padding-inline: 4px; }
</style>
