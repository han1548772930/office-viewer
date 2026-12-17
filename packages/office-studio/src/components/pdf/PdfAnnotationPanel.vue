<script setup lang="ts">
import { PdfAnnotationType } from '../../features/pdf/pdf-kinds.ts'
import { pdfMentionKey, pdfMentionRuns } from '../../features/pdf/pdf-annotation-mentions.ts'
import type { PdfElementSlot } from '../../features/pdf/pdf-element-stack.ts'
import { computed, ref, shallowRef, useId, watch } from 'vue'
import { Button, Dropdown, Empty, Form, FormItem, Pagination, Select, Tooltip, theme } from 'antdv-next'
import { RotateCw, Layers, Eye, EyeOff, Lock, LockOpen, Check, MessageSquarePlus, Pencil, RotateCcw, Trash2, X } from 'lucide-vue-next'
import { pdfCommentThreads, type PdfPanelAnnotation } from '../../features/pdf/pdf-comment-threads.ts'
import { annotationHex, PDF_ANNOTATION_LABELS } from './pdf-annotation-tools.ts'
import { pdfStampLabel } from './pdf-stamp-tools.ts'
import { revealPdfPanelItem, usePdfPanelReveal } from './use-pdf-panel-reveal.ts'

const props = defineProps<{ userId?: string; unread?: ReadonlySet<string>; annotations: readonly PdfPanelAnnotation[]; selected?: string; pageId: string; scope: 'current' | 'all'; editable: boolean; resolvable: boolean
  interactionOwner?: unknown; revision?: number; interactionCurrent?: (owner: unknown, revision: number, pageId: string) => boolean
  elementOrder?: (pageId: string) => readonly PdfElementSlot[]; crossLayers?: boolean
  transformDisabled?: boolean; orderDisabled?: boolean; stateDisabled?: boolean; updateDisabled?: boolean; removeDisabled?: boolean; replyDisabled?: boolean; closeDisabled?: boolean; selectDisabled?: boolean; navigationDisabled?: boolean; scopeDisabled?: boolean }>()
const emit = defineEmits<{ select: [annotation: PdfPanelAnnotation]; edit: [annotation: PdfPanelAnnotation]; remove: [annotation: PdfPanelAnnotation]; reply: [annotation: PdfPanelAnnotation];
  transform: [annotation: PdfPanelAnnotation, value: string]
  order: [annotation: PdfPanelAnnotation, value: string]
  state: [annotation: PdfPanelAnnotation, value: 'show' | 'hide' | 'lock' | 'unlock']
  resolve: [annotation: PdfPanelAnnotation]; scope: [scope: 'current' | 'all']; close: [] }>()
const { token } = theme.useToken()
const cannotReach = (item: PdfPanelAnnotation) => item.visible === false || item.locked || item.readOnly || !!props.navigationDisabled && item.pageId !== props.pageId
type MenuKind = 'order' | 'transform'
const layerMenu = shallowRef<{ kind: MenuKind; pageId: string; id: string; revision?: number; owner: unknown }>()
const layerPositions = computed(() => {
  void props.revision
  const pages = new Map<string, { ids: Map<string, number>; slots: readonly PdfElementSlot[] }>()
  const grouped = new Map<string, PdfElementSlot[]>()
  for (const { pageId, id } of props.annotations) {
    const list = grouped.get(pageId) ?? []
    list.push({ layer: 'annotation', id })
    grouped.set(pageId, list)
  }
  for (const [pageId, list] of grouped) {
    const slots = props.elementOrder?.(pageId) ?? list
    const ids = new Map<string, number>()
    slots.forEach((slot, index) => { if (slot.layer === 'annotation') ids.set(slot.id, index) })
    pages.set(pageId, { ids, slots })
  }
  return pages
})
watch([() => props.revision, () => props.interactionOwner, () => props.transformDisabled, () => props.orderDisabled, () => props.editable,
  () => props.scope, () => props.pageId], () => { layerMenu.value = undefined }, { flush: 'sync' })
function openLayerMenu(item: PdfPanelAnnotation, open: boolean, kind: MenuKind = 'order') {
  if (open) layerMenu.value = { kind, id: item.id, pageId: item.pageId, revision: props.revision, owner: props.interactionOwner }
  else if (isLayerMenu(item, kind)) {
    // A menu can emit openChange(false) before the click for the same activation.
    const closing = layerMenu.value
    queueMicrotask(() => { if (layerMenu.value === closing) layerMenu.value = undefined })
  }
}
function isLayerMenu(item: PdfPanelAnnotation, kind: MenuKind = 'order') {
  return layerMenu.value?.kind === kind && layerMenu.value.id === item.id && layerMenu.value.pageId === item.pageId
}
function layerMenuProps(item: PdfPanelAnnotation, kind: MenuKind = 'order') {
  const entries = layerPositions.value.get(item.pageId), index = entries?.ids.get(item.id)
  const slots = entries?.slots ?? []
  const blocked = (to: number) => index === undefined || index === to || to < 0 || to >= slots.length || !props.crossLayers
    && slots.slice(Math.min(index, to), Math.max(index, to) + 1).some(slot => slot.layer === 'content')
  const items = kind === 'transform' ? [
    { key: 'rotate-left', label: '向左旋转 90°', disabled: false }, { key: 'rotate-right', label: '向右旋转 90°', disabled: false },
    { key: 'flip-horizontal', label: '水平翻转', disabled: false }, { key: 'flip-vertical', label: '垂直翻转', disabled: false },
  ] : [{ key: 'front', label: '置于顶层', disabled: blocked(slots.length - 1) }, { key: 'forward', label: '上移一层', disabled: blocked((index ?? -1) + 1) },
    { key: 'backward', label: '下移一层', disabled: blocked((index ?? 0) - 1) }, { key: 'back', label: '置于底层', disabled: blocked(0) }]
  const context = layerMenu.value
  return { items, onClick: ({ key }: { key: string | number }) => {
    if (!context || context !== layerMenu.value || !isLayerMenu(item, kind) || !props.editable
      || (kind === 'order' ? props.orderDisabled : props.transformDisabled)
      || context.revision !== props.revision || context.owner !== props.interactionOwner || item.locked || item.readOnly
      || !items.some(option => option.key === key && !option.disabled)) return
    layerMenu.value = undefined
    if (kind === 'order') emit('order', item, String(key))
    else emit('transform', item, String(key))
  } }
}
const SIZE = 15
const page = ref(1)
const list = ref<HTMLElement>()
const selectionReveal = usePdfPanelReveal(() => list.value)
const filterId = useId()
const scopeId = useId()
const filter = ref('all')
const filterOptions = computed(() => [
  { value: 'all', label: '全部' },
  ...(props.userId ? [{ value: 'mine', label: '提及我' }, { value: 'unread', label: '未读提及' }] : []),
  { value: 'open', label: '未解决' }, { value: 'resolved', label: '已解决' },
])
const filtered = computed(() => {
  const threads = pdfCommentThreads(props.annotations)
  if (filter.value === 'unread') return threads.filter(thread => [thread.root, ...thread.replies]
    .some(note => props.unread?.has(pdfMentionKey(note.pageId, note.id))))
  if (filter.value === 'mine') return threads.filter(thread => [thread.root, ...thread.replies]
    .some(note => note.mentions?.some(m => !!m.userId && m.userId === props.userId)))
  return filter.value === 'all' ? threads : threads.filter(thread => !!thread.root.resolved === (filter.value === 'resolved'))
})
const visible = computed(() => filtered.value.slice((page.value - 1) * SIZE, page.value * SIZE))
watch(() => filtered.value.length, length => { page.value = Math.max(1, Math.min(page.value, Math.ceil(length / SIZE))) })
watch([page, filter], () => { layerMenu.value = undefined }, { flush: 'sync' })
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
          <span>{{ annotation.kind === PdfAnnotationType.STAMP ? pdfStampLabel(annotation) : PDF_ANNOTATION_LABELS[annotation.kind] }}{{ annotation.parentId ? ' · 回复' : '' }}</span>
          <span v-if="unread?.has(pdfMentionKey(annotation.pageId, annotation.id))" class="pdf-annotation-mention">未读</span>
          <span v-if="annotation.resolved" class="pdf-annotation-resolved">已解决</span>
          <span v-if="scope === 'all' && annotation === thread.root">第 {{ annotation.pageNumber }} 页</span>
          <span v-if="annotation.author" class="pdf-annotation-author" :title="annotation.author">{{ annotation.author }}</span>
        </Button>
        <div v-if="annotation.stampDate || annotation.content" class="pdf-annotation-content">
          <time v-if="annotation.stampDate" :datetime="annotation.stampDate">{{ annotation.stampDate }}</time>
          <div v-if="annotation.mentions?.length"><span v-for="(run, index) in pdfMentionRuns(annotation.content, annotation.mentions)" :key="index" :class="{ 'pdf-annotation-mention': run.mention }">{{ run.text }}</span></div>
          <div v-else-if="annotation.content">{{ annotation.content }}</div>
        </div>
        <div v-if="editable" class="pdf-annotation-actions">
          <Dropdown v-if="!annotation.parentId" :trigger="['click']"
            :menu="layerMenuProps(annotation, 'transform')" :open="isLayerMenu(annotation, 'transform')"
            @open-change="open => openLayerMenu(annotation, open, 'transform')">
            <Button type="text" size="small" aria-label="批注旋转与翻转" :disabled="transformDisabled || annotation.noteTransformable === false || annotation.stampTransformable === false || annotation.visible === false || annotation.readOnly || annotation.locked">
              <template #icon><RotateCw :size="14" /></template>
            </Button>
          </Dropdown>
          <Dropdown :trigger="['click']" :menu="layerMenuProps(annotation)" :open="isLayerMenu(annotation)"
            @open-change="open => openLayerMenu(annotation, open)">
            <Button type="text" size="small" aria-label="批注层序" :disabled="orderDisabled || annotation.readOnly || annotation.locked || (layerPositions.get(annotation.pageId)?.slots.length ?? 0) < 2">
              <template #icon><Layers :size="14" /></template>
            </Button>
          </Dropdown>
          <Tooltip :title="annotation.visible === false ? '显示批注' : '隐藏批注'">
            <Button type="text" size="small" :aria-label="annotation.visible === false ? '显示批注' : '隐藏批注'"
              :disabled="stateDisabled || annotation.readOnly" @click="emit('state', annotation, annotation.visible === false ? 'show' : 'hide')">
              <template #icon><EyeOff v-if="annotation.visible === false" :size="14" /><Eye v-else :size="14" /></template>
            </Button>
          </Tooltip>
          <Tooltip :title="annotation.locked ? '解锁批注' : '锁定批注'">
            <Button type="text" size="small" :aria-label="annotation.locked ? '解锁批注' : '锁定批注'"
              :disabled="stateDisabled || annotation.readOnly" @click="emit('state', annotation, annotation.locked ? 'unlock' : 'lock')">
              <template #icon><Lock v-if="annotation.locked" :size="14" /><LockOpen v-else :size="14" /></template>
            </Button>
          </Tooltip>
          <Tooltip title="编辑批注"><Button type="text" size="small" aria-label="编辑批注" :disabled="updateDisabled || cannotReach(annotation)" @click="emit('edit', annotation)"><template #icon><Pencil :size="14" /></template></Button></Tooltip>
          <Tooltip v-if="annotation.kind === PdfAnnotationType.TEXT" title="回复便签"><Button type="text" size="small" aria-label="回复便签" :disabled="replyDisabled || cannotReach(annotation)" @click="emit('reply', annotation)"><template #icon><MessageSquarePlus :size="14" /></template></Button></Tooltip>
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
.pdf-annotation-mention { color: v-bind('token.colorPrimaryText'); font-weight: 600; }
.pdf-annotation-content { padding: 6px; font-size: 12px; white-space: pre-wrap; overflow-wrap: anywhere; }
.pdf-annotation-actions { display: flex; flex-wrap: wrap; justify-content: flex-end; gap: 1px; padding-inline: 4px; }
</style>
