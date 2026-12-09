<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, ColorPicker, Form, FormItem, Input, InputNumber, Modal } from 'antdv-next'
import { annotationHex, annotationRgb, PDF_ANNOTATION_LABELS, type PdfAnnotationStyle } from './pdf-annotation-tools.ts'
import type { PdfAnnotationDialogRequest } from './use-pdf-annotations.ts'

const props = defineProps<{ request?: PdfAnnotationDialogRequest; error: string; locked?: boolean }>()
const emit = defineEmits<{ submit: [style: PdfAnnotationStyle, content: string]; cancel: []; closed: [] }>()
const draft = ref({ color: '#ffcc00', opacity: 100 as number | null, lineWidth: 1.5 as number | null, content: '' })
const composing = ref(false)
const validation = ref('')
const title = computed(() => {
  const request = props.request
  if (!request) return '批注设置'
  if (request.annotation) return `编辑${PDF_ANNOTATION_LABELS[request.kind]}`
  if (request.input?.parentId) return '回复便签'
  if (request.input) return `添加${PDF_ANNOTATION_LABELS[request.kind]}`
  return `${PDF_ANNOTATION_LABELS[request.kind]}样式`
})
const editableContent = computed(() => !!props.request?.annotation || !!props.request?.input)
const lineWidthEnabled = computed(() => !!props.request && !['text', 'highlight'].includes(props.request.kind))

watch(() => props.request, request => {
  validation.value = ''
  composing.value = false
  if (!request) return
  draft.value = { color: annotationHex(request.style.color), opacity: Math.round(request.style.opacity * 100),
    lineWidth: request.style.lineWidth, content: request.annotation?.content ?? request.input?.content ?? '' }
}, { immediate: true })

function confirm(): void {
  if (!props.request || composing.value || props.locked) return
  const { color, opacity, lineWidth, content } = draft.value
  const rgb = annotationRgb(color)
  if (!rgb || opacity == null || !Number.isFinite(opacity) || opacity < 0 || opacity > 100 || lineWidth == null
    || !Number.isFinite(lineWidth) || lineWidth < 0 || lineWidth > 72) {
    validation.value = '请输入有效的批注颜色、透明度和线宽。'
    return
  }
  if (props.request.kind === 'text' && editableContent.value && !content.trim()) {
    validation.value = '请输入便签内容。'
    return
  }
  validation.value = ''
  emit('submit', { color: rgb, opacity: opacity / 100, lineWidth }, content)
}
</script>

<template>
  <Modal :open="!!request" :title="title" width="min(440px, calc(100vw - 24px))" :focusable="{ focusTriggerAfterClose: false }"
    :closable="{ afterClose: () => emit('closed'), disabled: composing }" :keyboard="!composing" :mask="{ closable: false }"
    ok-text="应用" cancel-text="取消" :ok-button-props="{ disabled: composing || locked }" destroy-on-hidden @ok="confirm" @cancel="emit('cancel')">
    <Form v-if="request" :model="draft" layout="vertical" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="颜色"><ColorPicker v-model:value="draft.color" aria-label="批注颜色" value-format="hex" disabled-alpha show-text /></FormItem>
      <FormItem label="不透明度"><InputNumber v-model:value="draft.opacity" aria-label="批注不透明度" :min="0" :max="100" :precision="0" suffix="%" /></FormItem>
      <FormItem v-if="lineWidthEnabled" label="线宽"><InputNumber v-model:value="draft.lineWidth" aria-label="批注线宽" :min="0" :max="72" :step="0.5" suffix="pt" /></FormItem>
      <FormItem v-if="editableContent" label="内容"><Input.TextArea v-model:value="draft.content" aria-label="批注内容" :rows="5" :maxlength="Math.max(16000, request.annotation?.content.length ?? 0)" /></FormItem>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
    </Form>
  </Modal>
</template>
