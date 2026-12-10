<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Button, Empty, Form, FormItem, Pagination, Select, Tooltip, theme } from 'antdv-next'
import { Check, MessageSquarePlus, Pencil, RotateCcw, Trash2, X } from 'lucide-vue-next'
import { pdfCommentThreads, type PdfPanelAnnotation } from '../../features/pdf/pdf-comment-threads.ts'
import { annotationHex, PDF_ANNOTATION_LABELS } from './pdf-annotation-tools.ts'
import { pdfStampLabel } from './pdf-stamp-tools.ts'
import { revealPdfPanelItem, usePdfPanelReveal } from './use-pdf-panel-reveal.ts'

const props = defineProps<{ annotations: readonly PdfPanelAnnotation[]; selected?: string; pageId: string; scope: 'current' | 'all'; editable: boolean; resolvable: boolean
  interactionOwner?: unknown; revision?: number; interactionCurrent?: (owner: unknown, revision: number, pageId: string) => boolean
  updateDisabled?: boolean; removeDisabled?: boolean; replyDisabled?: boolean; closeDisabled?: boolean; selectDisabled?: boolean; navigationDisabled?: boolean; scopeDisabled?: boolean }>()
const emit = defineEmits<{ select: [annotation: PdfPanelAnnotation]; edit: [annotation: PdfPanelAnnotation]; remove: [annotation: PdfPanelAnnotation]; reply: [annotation: PdfPanelAnnotation];
  resolve: [annotation: PdfPanelAnnotation]; scope: [scope: 'current' | 'all']; close: [] }>()
const { token } = theme.useToken()
const cannotReach = (item: PdfPanelAnnotation) => !!props.navigationDisabled && item.pageId !== props.pageId
const SIZE = 15
const page = ref(1)
const list = ref<HTMLElement>()
const selectionReveal = usePdfPanelReveal(() => list.value)
const filterId = useId()
const scopeId = useId()
const filter = ref('all')
const filterOptions = [{ value: 'all', label: '全部' }, { value: 'open', label: '未解决' }, { value: 'resolved', label: '已解决' }]
const filtered = computed(() => {
  const threads = pdfCommentThreads(props.annotations)
  return filter.value === 'all' ? threads : threads.filter(thread => !!thread.root.resolved === (filter.value === 'resolved'))
})
const visible = computed(() => filtered.value.slice((page.value - 1) * SIZE, page.value * SIZE))
watch(() => filtered.value.length, length => { page.value = Math.max(1, Math.min(page.value, Math.ceil(length / SIZE))) })
watch([filter, () => props.scope], () => { page.value = 1 })
watch([() => props.selected, () => props.pageId, filtered], ([id, pageId, items]) => {
  const index = items.findIndex(thread => thread.root.pageId === pageId && [thread.root, ...thread.replies].some(annotation => annotation.id === id))
  if (index >= 0) page.value = Math.floor(index / SIZE) + 1
})
watch(() => props.interactionOwner, () => { page.value = 1; filter.value = 'all'; selectionReveal.cancel() }, { flush: 'sync' })
watch([() => props.selected, () => props.pageId, () => props.interactionOwner, visible, list], ([id, pageId, owner], _previous, onCleanup) => {
  if (!id || !visible.value.some(thread => [thread.root, ...thread.replies].some(item => item.id === id && item.pageId === pageId))) return
  const revision = props.revision
  onCleanup(selectionReveal.cancel)
  void selectionReveal.reveal(() => props.selected === id && props.pageId === pageId && props.interactionOwner === owner
    && props.revision === revision && (revision === undefined || props.interactionCurrent?.(owner, revision, pageId) !== false), element => {
    const item = Array.from(element.querySelectorAll<HTMLElement>('[data-pdf-annotation-id]'))
      .find(item => item.dataset.pdfAnnotationId === id && item.dataset.pdfPageId === pageId)
    if (item) revealPdfPanelItem(element, item)
  })
}, { immediate: true, flush: 'post' })
</script>

<template>
  <aside class="pdf-annotation-panel" aria-label="PDF 批注">
    <header class="pdf-annotation-header">
      <span>批注</span>
      <Tooltip title="关闭批注"><Button type="text" size="small" aria-label="关闭批注" :disabled="closeDisabled" @click="emit('close')"><template #icon><X :size="15" /></template></Button></Tooltip>
    </header>
    <Form class="pdf-annotation-filter" layout="inline">
      <FormItem label="范围" :html-for="scopeId">
        <Select :id="scopeId" :value="scope" :options="[{ value: 'current', label: '当前页' }, { value: 'all', label: '全部页面' }]"
          :virtual="false" :disabled="scopeDisabled" size="small" @update:value="value => emit('scope', value as 'current' | 'all')" />
      </FormItem>
      <FormItem label="状态" :html-for="filterId">
        <Select :id="filterId" v-model:value="filter" :options="filterOptions" :virtual="false" size="small" />
      </FormItem>
    </Form>
    <div ref="list" class="pdf-annotation-list">
      <Empty v-if="!filtered.length" :description="annotations.length ? '没有符合条件的批注' : scope === 'all' ? '暂无批注' : '本页暂无批注'" />
      <section v-for="thread in visible" :key="thread.key" class="pdf-comment-thread">
      <article v-for="annotation in [thread.root, ...thread.replies]" :key="annotation.id" class="pdf-annotation-item"
        :data-pdf-annotation-id="annotation.id" :data-pdf-page-id="annotation.pageId"
        :class="{ 'is-selected': selected === annotation.id && pageId === annotation.pageId, 'is-reply': annotation !== thread.root }">
        <Button type="text" block class="pdf-annotation-select" :disabled="selectDisabled || cannotReach(annotation)" :aria-pressed="selected === annotation.id && pageId === annotation.pageId" @click="emit('select', annotation)">
          <span class="pdf-annotation-swatch" :style="{ background: annotationHex(annotation.color) }" aria-hidden="true" />
          <span>{{ annotation.kind === 'stamp' ? pdfStampLabel(annotation) : PDF_ANNOTATION_LABELS[annotation.kind] }}{{ annotation.parentId ? ' · 回复' : '' }}</span>
          <span v-if="annotation.resolved" class="pdf-annotation-resolved">已解决</span>
          <span v-if="scope === 'all' && annotation === thread.root">第 {{ annotation.pageNumber }} 页</span>
          <span v-if="annotation.author" class="pdf-annotation-author" :title="annotation.author">{{ annotation.author }}</span>
        </Button>
        <div v-if="annotation.stampDate || annotation.content" class="pdf-annotation-content">
          <time v-if="annotation.stampDate" :datetime="annotation.stampDate">{{ annotation.stampDate }}</time>
          <div v-if="annotation.content">{{ annotation.content }}</div>
        </div>
        <div v-if="editable" class="pdf-annotation-actions">
          <Tooltip title="编辑批注"><Button type="text" size="small" aria-label="编辑批注" :disabled="updateDisabled || cannotReach(annotation)" @click="emit('edit', annotation)"><template #icon><Pencil :size="14" /></template></Button></Tooltip>
          <Tooltip v-if="annotation.kind === 'text'" title="回复便签"><Button type="text" size="small" aria-label="回复便签" :disabled="replyDisabled || cannotReach(annotation)" @click="emit('reply', annotation)"><template #icon><MessageSquarePlus :size="14" /></template></Button></Tooltip>
          <Tooltip v-if="!annotation.parentId" :title="annotation.resolved ? '重新打开批注' : '解决批注'">
            <Button type="text" size="small" :aria-label="annotation.resolved ? '重新打开批注' : '解决批注'" :disabled="!resolvable || cannotReach(annotation)" @click="emit('resolve', annotation)">
              <template #icon><RotateCcw v-if="annotation.resolved" :size="14" /><Check v-else :size="14" /></template>
            </Button>
          </Tooltip>
          <Tooltip title="删除批注"><Button type="text" size="small" danger aria-label="删除批注" :disabled="removeDisabled || cannotReach(annotation)" @click="emit('remove', annotation)"><template #icon><Trash2 :size="14" /></template></Button></Tooltip>
        </div>
      </article>
      </section>
    </div>
    <Pagination v-if="filtered.length > SIZE" v-model:current="page" :total="filtered.length" :page-size="SIZE" simple size="small" :show-size-changer="false" />
  </aside>
</template>

<style scoped>
.pdf-annotation-panel { display: flex; flex: 0 0 clamp(180px, 21vw, 285px); flex-direction: column; min-width: 0; min-height: 0; border-inline-start: 1px solid v-bind('token.colorBorderSecondary'); background: v-bind('token.colorBgContainer'); }
.pdf-annotation-header { display: flex; flex: 0 0 34px; align-items: center; justify-content: space-between; gap: 4px; padding-inline: 10px 6px; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.pdf-annotation-filter { padding: 6px 8px 0; }
.pdf-annotation-filter :deep(.ant-select) { min-width: 75px; }
.pdf-annotation-list { flex: 1 1 auto; padding: 6px; min-height: 0; overflow: auto; overflow-anchor: none; overscroll-behavior: contain; }
.pdf-annotation-item { border-bottom: 1px solid v-bind('token.colorBorderSecondary'); padding-block: 4px; }
.pdf-annotation-item.is-selected { background: v-bind('token.colorPrimaryBg'); }
.pdf-annotation-item.is-reply { margin-inline-start: 12px; border-inline-start: 2px solid v-bind('token.colorBorderSecondary'); }
.pdf-annotation-select { display: flex; justify-content: flex-start; align-items: center; gap: 5px; min-width: 0; padding-inline: 6px; height: auto; min-height: 28px; white-space: normal; }
.pdf-annotation-swatch { display: inline-block; width: 12px; height: 12px; flex: none; border-radius: 2px; border: 1px solid v-bind('token.colorBorder'); }
.pdf-annotation-author { flex: 1; min-width: 0; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; text-align: end; color: v-bind('token.colorTextSecondary'); font-size: 11px; }
.pdf-annotation-resolved { color: v-bind('token.colorSuccessText'); font-size: 11px; }
.pdf-annotation-content { padding: 6px; font-size: 12px; white-space: pre-wrap; overflow-wrap: anywhere; }
.pdf-annotation-actions { display: flex; justify-content: flex-end; gap: 1px; padding-inline: 4px; }
</style>
