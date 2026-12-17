<script setup lang="ts">
import { PdfAnnotationType } from '../../features/pdf/pdf-kinds.ts'
import type { OfficeDirectoryMember, OfficeDirectoryPage, OfficeDirectoryQuery } from '../../features/collaboration/office-external-access.ts'
import { appendMentionMembers, pdfMentionQuery, insertPdfMention, retainPdfMentions, type PdfAnnotationMention } from '../../features/pdf/pdf-annotation-mentions.ts'
import { computed, nextTick, ref, shallowRef, useId, watch } from 'vue'
import { Alert, Button, ColorPicker, Form, FormItem, Input, InputNumber, Modal, Checkbox, Select } from 'antdv-next'
import { normalizePdfDividerStyle, type PdfDividerStrokeStyle } from '../../features/pdf/pdf-content-object-model.ts'
import { annotationHex, annotationRgb, PDF_ANNOTATION_LABELS, type PdfAnnotationStyle } from './pdf-annotation-tools.ts'
import { PDF_CUSTOM_IMAGE_STAMP, PDF_CUSTOM_TEXT_STAMP, validPdfStampText } from '../../features/pdf/pdf-stamps.ts'
import type { PdfAnnotationDialogRequest } from './use-pdf-annotations.ts'

const props = defineProps<{ request?: PdfAnnotationDialogRequest; error: string; locked?: boolean
  directory?: (query: OfficeDirectoryQuery, signal: AbortSignal) => Promise<OfficeDirectoryPage | false> }>()
const emit = defineEmits<{ submit: [style: PdfAnnotationStyle, content: string, mentions?: readonly PdfAnnotationMention[]]; cancel: []; closed: [] }>()
const draft = ref({ color: '#ffcc00', opacity: 100 as number | null, lineWidth: 1.5 as number | null, content: '' })
const stroke = ref({ enabled: false, color: '', inheritColor: true, inheritOpacity: true, opacity: 100 as number | null,
  dash: '', phase: 0 as number | null, miter: 10 as number | null, cap: 'round' as PdfDividerStrokeStyle['lineCap'], join: 'round' as PdfDividerStrokeStyle['lineJoin'] })
const supportsStroke = computed(() => props.request && !['text', 'stamp'].includes(props.request.kind))
const independent = computed(() => supportsStroke.value && props.request?.kind !== PdfAnnotationType.INK)
const composing = ref(false)
const mentions = ref<readonly PdfAnnotationMention[]>([])
watch(() => draft.value.content, (content, previous) => {
  mentions.value = retainPdfMentions(previous, content, mentions.value) ?? []
}, { flush: 'sync' })
const validation = ref('')
const imageStamp = computed(() => props.request?.annotation?.stampName === PDF_CUSTOM_IMAGE_STAMP)
const customStamp = computed(() => (props.request?.annotation ?? props.request?.input)?.stampName === PDF_CUSTOM_TEXT_STAMP)
const title = computed(() => {
  const request = props.request
  if (!request) return '批注设置'
  if (customStamp.value) return request.annotation ? '编辑文字图章' : '自定义文字图章'
  if (request.annotation) return `编辑${PDF_ANNOTATION_LABELS[request.kind]}`
  if (request.input?.parentId) return '回复便签'
  if (request.input) return `添加${PDF_ANNOTATION_LABELS[request.kind]}`
  return `${PDF_ANNOTATION_LABELS[request.kind]}样式`
})
const editableContent = computed(() => !!props.request?.annotation || !!props.request?.input)
const lineWidthEnabled = computed(() => !!props.request && !['text', 'highlight'].includes(props.request.kind) || stroke.value.enabled)

watch(() => props.request, request => {
  validation.value = ''
  composing.value = false
  if (!request) return
  const paint = request.style.paint
  stroke.value = { enabled: !!paint, color: annotationHex(paint?.color ?? request.style.color), inheritColor: !paint?.color,
    inheritOpacity: paint?.inheritOpacity ?? true, opacity: (paint?.style.opacity ?? request.style.opacity) * 100,
    dash: paint?.style.dash.join(' ') ?? '', phase: paint?.style.dashPhase ?? 0,
    miter: paint?.style.miterLimit ?? 10, cap: paint?.style.lineCap ?? 'round', join: paint?.style.lineJoin ?? 'round' }
  draft.value = { color: annotationHex(request.style.color), opacity: Math.round(request.style.opacity * 100),
    lineWidth: request.style.lineWidth, content: request.annotation?.content ?? request.input?.content ?? '' }
  mentions.value = (request.annotation ?? request.input)?.mentions ?? []
}, { immediate: true })

const memberId = useId()
const textarea = shallowRef<HTMLTextAreaElement>()
const cursor = ref({ start: 0, end: 0 })
const candidates = shallowRef<OfficeDirectoryMember[]>([])
const nextCursor = ref<string>()
const loading = ref(false), directoryError = ref('')
const lookup = computed(() => props.request?.kind === PdfAnnotationType.TEXT && editableContent.value && !props.locked && props.directory)
const search = computed(() => cursor.value.start === cursor.value.end
  ? pdfMentionQuery(draft.value.content, cursor.value.start, mentions.value) : undefined)
const options = computed(() => candidates.value.map(m => ({ label: `${m.displayName} (${m.userId})`, value: m.userId })))
watch(() => props.request, () => {
  const end = draft.value.content.length
  cursor.value = { start: end, end }; textarea.value = undefined
}, { immediate: true })
function rememberSelection(event: Event) {
  const target = event.target
  if (!(target instanceof HTMLTextAreaElement)) return
  textarea.value = target
  cursor.value = { start: target.selectionStart, end: target.selectionEnd }
}
let more: (() => void) | undefined
watch([lookup, () => search.value?.search, composing, () => props.request], ([directory, term, ime], _, cleanup) => {
  candidates.value = []; nextCursor.value = undefined; directoryError.value = ''; loading.value = false; more = undefined
  if (!directory || ime) return
  const controller = new AbortController(), { signal } = controller
  const seen = new Set<string>(), users = new Map<string, OfficeDirectoryMember | null>()
  let received = 0
  async function load() {
    if (loading.value || signal.aborted || !directory) return
    loading.value = true; directoryError.value = ''
    try {
      const page = await directory({ kind: 'mention', search: term, after: nextCursor.value }, signal)
      if (signal.aborted) return
      if (!page) throw new Error('无法查询成员。')
      received += page.members.length
      if (page.nextAfter && seen.has(page.nextAfter) || seen.size >= 1000 || received > 10000) {
        nextCursor.value = undefined
        throw new Error('请在 @ 后输入更具体的成员名称。')
      }
      candidates.value = appendMentionMembers(users, page.members)
      if (page.nextAfter) seen.add(page.nextAfter)
      nextCursor.value = page.nextAfter ?? undefined
    } catch (error) {
      if (!signal.aborted) directoryError.value = error instanceof Error ? error.message : '无法查询成员。'
    } finally { if (!signal.aborted) loading.value = false }
  }
  more = load
  const timer = setTimeout(load, 180)
  cleanup(() => { clearTimeout(timer); controller.abort() })
}, { immediate: true, flush: 'sync' })
function chooseMember(id: unknown) {
  const member = candidates.value.find(m => m.userId === id)
  if (!lookup.value || composing.value || !member) return
  try {
    const result = insertPdfMention(draft.value.content, mentions.value, search.value?.start ?? cursor.value.start, cursor.value.end, member)
    draft.value.content = result.content
    mentions.value = result.mentions
    cursor.value = { start: result.caret, end: result.caret }; validation.value = ''
    const target = textarea.value
    void nextTick(() => {
      if (target?.isConnected && target === textarea.value && target.value === result.content) {
        target.focus(); target.setSelectionRange(result.caret, result.caret)
      }
    })
  } catch (error) { validation.value = error instanceof Error ? error.message : '无法插入提及。' }
}

function confirm(): void {
  if (!props.request || composing.value || props.locked) return
  const { color, opacity, lineWidth, content } = draft.value
  if (customStamp.value && !validPdfStampText(content)) {
    validation.value = '请输入 1 至 127 个字符的单行文字。'
    return
  }
  const rgb = annotationRgb(color)
  if (!rgb || opacity == null || !Number.isFinite(opacity) || opacity < 0 || opacity > 100 || lineWidth == null
    || !Number.isFinite(lineWidth) || lineWidth < 0 || lineWidth > 72) {
    validation.value = '请输入有效的批注颜色、透明度和线宽。'
    return
  }
  if (props.request.kind === PdfAnnotationType.TEXT && editableContent.value && (!content.trim()
    || props.request.input?.parentId && mentions.value.length === 1 && content.trim() === mentions.value[0]?.label)) {
    validation.value = '请输入便签内容。'
    return
  }
  validation.value = ''
  const appearance: PdfAnnotationStyle = { color: rgb, opacity: opacity / 100, lineWidth }
  if (supportsStroke.value) {
    const pen = stroke.value
    if (!pen.enabled) appearance.paint = undefined
    else {
      const inkColor = independent.value && !pen.inheritColor ? annotationRgb(pen.color) : undefined
      const inheritOpacity = !independent.value || pen.inheritOpacity
      if (independent.value && !pen.inheritColor && !inkColor || !inheritOpacity && pen.opacity == null || pen.phase == null || pen.join === 'miter' && pen.miter == null) {
        validation.value = '请填写有效的描边颜色、不透明度、虚线偏移和尖角限制。'
        return
      }
      try {
        const dash = pen.dash.trim() ? pen.dash.trim().split(/[\s,，]+/).map(Number) : []
        const style = normalizePdfDividerStyle({ dash, dashPhase: pen.phase, lineCap: pen.cap, lineJoin: pen.join,
          miterLimit: pen.miter ?? props.request.style.paint?.style.miterLimit, opacity: inheritOpacity ? 1 : pen.opacity! / 100 })
        appearance.paint = { style, inheritOpacity, ...(inkColor && { color: inkColor }) }
      } catch {
        validation.value = '请检查描边参数。虚线长度最多 32 个非负数，且不能全为零。'
        return
      }
    }
  }
  emit('submit', appearance, content, mentions.value)
}
</script>

<template>
  <Modal :open="!!request" :title="title" width="min(440px, calc(100vw - 24px))" :focusable="{ focusTriggerAfterClose: false }"
    :closable="{ afterClose: () => emit('closed'), disabled: composing }" :keyboard="!composing" :mask="{ closable: false }"
    ok-text="应用" cancel-text="取消" :ok-button-props="{ disabled: composing || locked }" destroy-on-hidden @ok="confirm" @cancel="emit('cancel')">
    <Form v-if="request" :model="draft" layout="vertical" style="max-height: 65dvh; overflow-y: auto" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem v-if="!imageStamp" label="颜色"><ColorPicker v-model:value="draft.color" aria-label="批注颜色" value-format="hex" disabled-alpha show-text /></FormItem>
      <FormItem v-if="!imageStamp || request.annotation?.stampImageAssetId" label="不透明度"><InputNumber v-model:value="draft.opacity" aria-label="批注不透明度" :min="0" :max="100" :precision="0" suffix="%" /></FormItem>
      <FormItem v-if="supportsStroke"><Checkbox v-model:checked="stroke.enabled">{{ independent ? '自定义描边' : '自定义笔触' }}</Checkbox></FormItem>
      <template v-if="supportsStroke && stroke.enabled">
        <template v-if="independent">
          <FormItem><Checkbox v-model:checked="stroke.inheritColor">沿用批注颜色</Checkbox></FormItem>
          <FormItem v-if="!stroke.inheritColor" label="描边颜色"><ColorPicker v-model:value="stroke.color" aria-label="描边颜色" value-format="hex" disabled-alpha show-text /></FormItem>
          <FormItem><Checkbox v-model:checked="stroke.inheritOpacity">沿用批注不透明度</Checkbox></FormItem>
          <FormItem v-if="!stroke.inheritOpacity" label="描边不透明度"><InputNumber v-model:value="stroke.opacity" aria-label="描边不透明度" :min="0" :max="100" suffix="%" /></FormItem>
        </template>
        <FormItem label="虚线长度（pt）"><Input v-model:value="stroke.dash" aria-label="虚线长度" placeholder="线段和间隔用空格分隔，留空为实线" :maxlength="512" /></FormItem>
        <FormItem label="虚线偏移"><InputNumber v-model:value="stroke.phase" aria-label="虚线偏移" :min="0" :max="1000000" suffix="pt" /></FormItem>
        <FormItem label="线帽"><Select v-model:value="stroke.cap" aria-label="线帽" :options="[{ value: 'butt', label: '平头' }, { value: 'round', label: '圆头' }, { value: 'square', label: '方头' }]" /></FormItem>
        <FormItem label="连接"><Select v-model:value="stroke.join" aria-label="连接" :options="[{ value: 'miter', label: '尖角' }, { value: 'round', label: '圆角' }, { value: 'bevel', label: '斜角' }]" /></FormItem>
        <FormItem v-if="stroke.join === 'miter'" label="尖角限制"><InputNumber v-model:value="stroke.miter" aria-label="尖角限制" :min="1" :max="1000000" /></FormItem>
      </template>
      <FormItem v-if="lineWidthEnabled && !customStamp && !imageStamp" label="线宽"><InputNumber v-model:value="draft.lineWidth" aria-label="批注线宽" :min="0" :max="72" :step="0.5" suffix="pt" /></FormItem>
      <FormItem v-if="customStamp" label="图章文字"><Input v-model:value="draft.content" aria-label="图章文字" /></FormItem>
      <FormItem v-else-if="editableContent" label="内容"><Input.TextArea v-model:value="draft.content" aria-label="批注内容"
        @focus="rememberSelection" @input="rememberSelection" @click="rememberSelection" @keyup="rememberSelection" @select="rememberSelection" @blur="rememberSelection" :rows="5" :maxlength="Math.max(16000, request.annotation?.content.length ?? 0)" /></FormItem>
      <FormItem v-if="lookup" label="提及成员" :html-for="memberId">
        <Select :id="memberId" :value="null" :options="options" :loading="loading" :disabled="composing"
          :placeholder="search ? `@${search.search} · 选择成员` : '在批注中输入 @ 搜索，或从列表选择'" @update:value="chooseMember" />
        <Button v-if="nextCursor || directoryError" type="link" :loading="loading" @click="more?.()">{{ directoryError ? '重新查询' : '更多成员' }}</Button>
        <Alert v-if="directoryError" type="warning" :message="directoryError" />
      </FormItem>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
    </Form>
  </Modal>
</template>
