<script setup lang="ts">
import { computed, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Form, FormItem, InputNumber, Modal, Select } from 'antdv-next'
import type { DocumentWatermarkModel, DocumentWatermarkPlacement, DocumentWatermarkRule, DocumentWatermarkScope } from '../../domain/document-watermark'
import type { SheetWatermarkModel } from '../../domain/sheet-watermark'
import type { SheetImageResource } from '../../domain/sheet-images'
import { documentId } from '../../features/document/model/document-model'
import { DOCUMENT_WATERMARK_MAX_RULES, normalizeDocumentWatermark } from '../../features/document/watermark/document-watermark-model'
import { createSheetWatermark } from '../../features/sheet-watermark/sheet-watermark-model'
import { prepareSheetImageFiles } from '../../features/sheet-images/sheet-image-io'
import type { SheetWatermarkEditorRequest } from '../spreadsheet/use-sheet-watermark'
import SheetWatermarkDialog from '../spreadsheet/SheetWatermarkDialog.vue'
import type { DocumentWatermarkDialogRequest } from './document-watermark-dialog-types'
import DocumentWatermarkPlacementFields from './DocumentWatermarkPlacementFields.vue'

const props = defineProps<{ request: DocumentWatermarkDialogRequest | null; busy: boolean; error: string; readonlyReason: string }>()
const emit = defineEmits<{ apply: [value: DocumentWatermarkModel]; cancel: []; closed: [] }>()
const draft = shallowRef<DocumentWatermarkModel>({ version: 1, rules: [] }), selectedId = ref(''), composition = ref(false), draftError = ref('')
const contentRequest = shallowRef<SheetWatermarkEditorRequest | null>(null), contentOwner = ref(''), image = shallowRef<SheetImageResource>(), imageBusy = ref(false), imageError = ref('')
let imageController: AbortController | undefined
const disabled = computed(() => props.busy || !!props.readonlyReason)
const selected = computed(() => draft.value.rules.find(rule => rule.id === selectedId.value))
const position = computed(() => draft.value.rules.findIndex(rule => rule.id === selectedId.value))
const options = computed(() => draft.value.rules.map((rule, index) => ({ value: rule.id, label: `${index + 1}. ${rule.watermark.type === 'text'
  ? rule.watermark.config.text?.content ?? '文字水印' : rule.watermark.type === 'image' ? '图片水印' : '用户信息水印'}` })))
function cancelContent() { imageController?.abort(); imageController = undefined; contentRequest.value = null; image.value = undefined; imageBusy.value = false; imageError.value = '' }
watch(() => props.request, request => {
  cancelContent(); draft.value = request ? normalizeDocumentWatermark(request.watermark) : { version: 1, rules: [] }
  selectedId.value = draft.value.rules[0]?.id ?? ''; draftError.value = ''; composition.value = false
}, { immediate: true, flush: 'sync' })
function updateRule(patch: Partial<DocumentWatermarkRule>) {
  if (disabled.value || !selected.value) return
  draft.value = { version: 1, rules: draft.value.rules.map(rule => rule.id === selectedId.value ? { ...rule, ...patch } : rule) }
}
function add() {
  if (disabled.value || !props.request || draft.value.rules.length >= DOCUMENT_WATERMARK_MAX_RULES) return
  const id = documentId('watermark'), page = props.request.page
  const rule: DocumentWatermarkRule = { id, scope: { kind: 'document' }, layer: 'behindText', watermark: createSheetWatermark('text', {
    content: '机密', repeat: false, x: page.width / 2, y: page.height / 2, fontSize: 48, opacity: .15, rotate: -45 }) }
  draft.value = { version: 1, rules: [...draft.value.rules, rule] }; selectedId.value = id
}
function remove() {
  if (disabled.value || !selected.value) return
  const index = position.value, rules = draft.value.rules.filter(rule => rule.id !== selectedId.value)
  draft.value = { version: 1, rules }; selectedId.value = rules[Math.min(index, rules.length - 1)]?.id ?? ''
}
function move(delta: -1 | 1) {
  const index = position.value, next = index + delta
  if (disabled.value || index < 0 || next < 0 || next >= draft.value.rules.length) return
  const rules = [...draft.value.rules], rule = rules.splice(index, 1)[0]!; rules.splice(next, 0, rule); draft.value = { version: 1, rules }
}
function scope(value: unknown) {
  if (!props.request || value !== 'document' && value !== 'section' && value !== 'pages') return
  const kind: DocumentWatermarkScope['kind'] = value
  if (kind === 'section' && !props.request.sections.length) return
  updateRule({ scope: kind === 'document' ? { kind } : kind === 'section' ? { kind, sectionId: props.request.sections[0]!.id }
    : { kind, startPage: props.request.page.index + 1, endPage: props.request.page.index + 1 } })
}
function setSection(value: unknown) {
  if (typeof value === 'string' && props.request?.sections.some(section => section.id === value)) updateRule({ scope: { kind: 'section', sectionId: value } })
}
function setLayer(value: unknown) { if (value === 'behindText' || value === 'inFrontOfText') updateRule({ layer: value }) }
function setHeaderStories(value: unknown) {
  if (disabled.value || !selected.value || !Array.isArray(value)) return
  if (value.some(story => story !== 'header' && story !== 'firstPageHeader' && story !== 'evenPageHeader')) return
  const stories = value.filter((story): story is 'header' | 'firstPageHeader' | 'evenPageHeader' =>
    story === 'header' || story === 'firstPageHeader' || story === 'evenPageHeader')
  draft.value = { version: 1, rules: draft.value.rules.map(rule => {
    if (rule.id !== selectedId.value) return rule
    const { headerStories: _previous, ...current } = rule
    return stories.length ? { ...current, headerStories: [...new Set(stories)] } : current
  }) }
}
function pageRange(edge: 'startPage' | 'endPage', value: unknown) {
  if (typeof value === 'number' && selected.value?.scope.kind === 'pages') updateRule({ scope: { ...selected.value.scope, [edge]: value } })
}
function editContent() {
  if (props.busy || !selected.value || !props.request) return
  contentOwner.value = selected.value.id; image.value = undefined; imageError.value = ''
  contentRequest.value = { watermark: selected.value.watermark, userId: props.request.userId, user: props.request.user }
}
function contentConfirmed(value: SheetWatermarkModel) {
  if (disabled.value || !contentRequest.value || contentOwner.value !== selected.value?.id) return
  const placement = selected.value.placement, profile = value.type === 'image' ? value.config.image! : value.type === 'text' ? value.config.text! : value.config.userInfo!
  const richText = value.type === 'text' ? value.config.text?.richText : undefined
  const width = value.type === 'image' ? value.config.image!.width : richText?.width ?? ('fitWidth' in profile ? profile.fitWidth : undefined) ?? placement?.width
  const height = value.type === 'image' ? value.config.image!.maintainAspectRatio ? value.config.image!.width / value.config.image!.originRatio : value.config.image!.height
    : richText?.height ?? ('fitHeight' in profile ? profile.fitHeight : undefined) ?? placement?.height
  updateRule({ watermark: value, ...(placement && width !== undefined && height !== undefined ? { placement: { ...placement, width, height } } : {}) }); cancelContent()
}
function placementChanged(value: DocumentWatermarkPlacement | undefined) {
  if (!selected.value || disabled.value) return
  const rule = selected.value, watermark = rule.watermark
  const profile = watermark.type === 'image' ? watermark.config.image! : watermark.type === 'text' ? watermark.config.text! : watermark.config.userInfo!
  const richText = watermark.type === 'text' ? watermark.config.text?.richText : undefined
  let nextWatermark = watermark
  if (value && richText && watermark.type === 'text') {
    const { fitWidth: _width, fitHeight: _height, ...text } = watermark.config.text!
    nextWatermark = { ...watermark, config: { ...watermark.config, text: { ...text, richText: { ...richText, width: value.width, height: value.height } } } }
  } else if (value) nextWatermark = { ...watermark, config: { ...watermark.config, [watermark.type]: { ...profile,
    ...(watermark.type === 'image' ? { width: value.width, height: value.height, maintainAspectRatio: false } : { fitWidth: value.width, fitHeight: value.height }) } } }
  updateRule({ placement: value, watermark: nextWatermark })
}
function detachPlacement() {
  if (!selected.value?.placement || disabled.value) return
  const rule = selected.value, profile = rule.watermark.type === 'image' ? rule.watermark.config.image! : rule.watermark.type === 'text' ? rule.watermark.config.text! : rule.watermark.config.userInfo!
  try {
    const original = props.request?.watermark.rules.find(candidate => candidate.id === rule.id)
    const coordinate = props.request?.resolvePosition?.(rule)
      ?? (JSON.stringify(original?.placement) === JSON.stringify(rule.placement) ? props.request?.resolvedPositions?.[rule.id] : undefined)
    if (!coordinate) throw new Error('当前页尚未完成来源布局，无法固定水印坐标。')
    updateRule({ placement: undefined, watermark: { ...rule.watermark, config: { ...rule.watermark.config,
      [rule.watermark.type]: { ...profile, x: coordinate.x, y: coordinate.y } } } }); draftError.value = ''
  } catch (reason) { draftError.value = reason instanceof Error ? reason.message : '无法读取当前水印位置。' }
}
async function prepareImage(files: File[]) {
  if (disabled.value || !contentRequest.value) return
  if (!files.length) { imageController?.abort(); imageController = undefined; image.value = undefined; imageBusy.value = false; imageError.value = ''; return }
  if (files.length !== 1) { imageError.value = '请选择一张水印图片。'; return }
  imageController?.abort(); const controller = imageController = new AbortController(), source = contentRequest.value, request = props.request
  imageBusy.value = true; imageError.value = ''
  try {
    const resources = await prepareSheetImageFiles(files, { signal: controller.signal })
    if (imageController === controller && contentRequest.value === source && props.request === request && !disabled.value) image.value = resources[0]
  } catch (reason) { if (!controller.signal.aborted && contentRequest.value === source) imageError.value = reason instanceof Error ? reason.message : '水印图片准备失败。' }
  finally { if (imageController === controller) { imageController = undefined; imageBusy.value = false } }
}
function apply() {
  if (disabled.value || composition.value || contentRequest.value) return
  try { const value = normalizeDocumentWatermark(draft.value); draftError.value = ''; emit('apply', value) }
  catch (reason) { draftError.value = reason instanceof Error ? reason.message : '请检查作者水印配置。' }
}
onUnmounted(cancelContent)
watch(disabled, value => { if (value) { imageController?.abort(); imageController = undefined; imageBusy.value = false } })
</script>
<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="Boolean(request)" title="文档作者水印" :width="620" :mask="{ closable: false }" :focus-trigger-after-close="false"
    :confirm-loading="busy" :keyboard="!composition" :ok-button-props="{ disabled: disabled || composition || Boolean(contentRequest) }"
    ok-text="应用" cancel-text="取消" destroy-on-hidden @ok="apply" @cancel="emit('cancel')">
    <Form v-if="request" :model="draft" layout="vertical" :disabled="disabled" @submit.prevent="apply" @compositionstart="composition = true" @compositionend="composition = false">
      <Alert v-if="readonlyReason" type="warning" :title="readonlyReason" show-icon />
      <FormItem label="水印对象"><Select v-model:value="selectedId" :options="options" :disabled="busy" aria-label="作者水印对象" /></FormItem>
      <div class="watermark-actions"><Button :disabled="disabled || draft.rules.length >= DOCUMENT_WATERMARK_MAX_RULES" @click="add">新增水印</Button><Button :disabled="disabled || !selected" @click="remove">删除水印</Button>
        <Button :disabled="disabled || position <= 0" @click="move(-1)">上移</Button><Button :disabled="disabled || position < 0 || position >= draft.rules.length - 1" @click="move(1)">下移</Button></div>
      <template v-if="selected">
        <FormItem label="应用范围"><Select :value="selected.scope.kind" aria-label="作者水印范围" :options="[{ value: 'document', label: '整个文档' }, { value: 'section', label: '指定节' }, { value: 'pages', label: '物理页范围' }]" @update:value="scope" /></FormItem>
        <FormItem v-if="selected.scope.kind === 'section'" label="所属节"><Select :value="selected.scope.sectionId" aria-label="作者水印所属节" :options="request.sections.map(section => ({ value: section.id, label: section.label }))" @update:value="setSection" /></FormItem>
        <div v-if="selected.scope.kind === 'pages'" class="watermark-range">
          <FormItem label="起始物理页"><InputNumber :value="selected.scope.startPage" :min="1" :max="40000" :precision="0" aria-label="水印起始物理页" @change="pageRange('startPage', $event)" /></FormItem>
          <FormItem label="结束物理页"><InputNumber :value="selected.scope.endPage" :min="1" :max="40000" :precision="0" aria-label="水印结束物理页" @change="pageRange('endPage', $event)" /></FormItem>
        </div>
        <FormItem label="层级"><Select :value="selected.layer" aria-label="作者水印层级" :options="[{ value: 'behindText', label: '文字下方' }, { value: 'inFrontOfText', label: '文字上方' }]" @update:value="setLayer" /></FormItem>
        <DocumentWatermarkPlacementFields :rule="selected" :request="request" :disabled="disabled" @change="placementChanged" @detach="detachPlacement" />
        <FormItem label="页眉类型"><Select mode="multiple" :value="selected.headerStories ?? []" allow-clear placeholder="全部页面（包括空白页）" aria-label="水印页眉类型"
          :options="[{ value: 'header', label: '普通页眉' }, { value: 'firstPageHeader', label: '首页页眉' }, { value: 'evenPageHeader', label: '偶数页页眉' }]" @update:value="setHeaderStories" /></FormItem>
        <FormItem label="内容与样式"><Button :disabled="busy" @click="editContent">{{ readonlyReason ? '查看水印内容' : '编辑水印内容' }}</Button></FormItem>
      </template>
      <Alert v-else type="info" title="当前没有作者水印。新增水印后可设置内容、范围和层级。" show-icon />
      <Alert v-if="draftError || error" type="error" :title="draftError || error" show-icon />
    </Form>
  </Modal>
  <SheetWatermarkDialog title="水印内容" :request="contentRequest" :busy="imageBusy || busy" :read-only="Boolean(readonlyReason)" :error="imageError" :prepared-image="image"
    @confirm="contentConfirmed" @cancel="cancelContent" @closed="cancelContent" @prepare-image="prepareImage" />
</template>
<style scoped>
.watermark-actions { display: flex; flex-wrap: wrap; gap: 8px; margin-block-end: 16px; }
.watermark-range { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
.watermark-range :deep(.ant-input-number) { width: 100%; }
</style>
