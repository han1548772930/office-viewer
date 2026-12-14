<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Form, FormItem, Input, InputNumber, Modal, Select } from 'antdv-next'
import { normalizedPdfUri, type PdfLinkAction, type PdfNamedNavigation, type PdfRectangle } from '../../features/pdf/pdf-link-model.ts'
import { pdfPageCaption } from '../../features/pdf/pdf-page-labels.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfLinkDialogRequest } from './use-pdf-link-editor.ts'
import { normalizePdfDestination, type PdfDestination } from '../../features/pdf/pdf-destination.ts'
import PdfDestinationFields from './PdfDestinationFields.vue'

const props = defineProps<{ request?: PdfLinkDialogRequest; pages: readonly PdfPage[]; pageLabels?: readonly string[]; pageId: string; error: string; locked?: boolean }>()
const emit = defineEmits<{ submit: [rectangle: PdfRectangle, target: PdfLinkAction]; cancel: []; closed: [] }>()
const fieldsId = useId()
const targetKinds = [{ label: '网页链接', value: 'uri' }, { label: '本文档中的页面', value: 'page' },
  { label: '首页', value: 'first' }, { label: '上一页', value: 'previous' },
  { label: '下一页', value: 'next' }, { label: '末页', value: 'last' }]
const axes = [{ id: 'x', label: '左侧' }, { id: 'y', label: '顶部' }, { id: 'width', label: '宽度' }, { id: 'height', label: '高度' }] as const
const draft = ref({ kind: 'uri' as 'uri' | 'page' | PdfNamedNavigation, url: '', pageId: '', x: 0 as number | null, y: 0 as number | null,
  width: 0 as number | null, height: 0 as number | null })
const fieldError = ref('')
const composing = ref(false)
const destination = ref<PdfDestination>()
const pageOptions = computed(() => props.pages.map((page, index) => ({ value: page.id, label: pdfPageCaption(page, index, props.pageLabels).title })))
const percentage = (value: number) => Math.round(value * 100_000) / 1000

watch(() => props.request, request => {
  fieldError.value = ''
  composing.value = false
  if (!request) return
  const target = request.link?.target
  destination.value = target?.kind === 'page' ? target.destination : undefined
  const { x, y, width, height } = request.rectangle
  draft.value = {
    kind: request.link?.navigation ?? target?.kind ?? 'uri', url: target?.kind === 'uri' ? target.url : '', pageId: target?.kind === 'page' ? target.pageId : props.pageId,
    x: percentage(x), y: percentage(y), width: percentage(x + width - percentage(x) / 100), height: percentage(y + height - percentage(y) / 100),
  }
}, { immediate: true })

function confirm(): void {
  if (!props.request || props.locked || composing.value) return
  const { kind, url, pageId, x, y, width, height } = draft.value
  let rectangle = props.request.rectangle
  if (!props.request.link) {
    if (x == null || y == null || width == null || height == null || ![x, y, width, height].every(Number.isFinite)
      || x < 0 || y < 0 || width <= 0 || height <= 0 || x + width > 100 + 1e-9 || y + height > 100 + 1e-9) {
      fieldError.value = '请输入页面内的有效区域。'
      return
    }
    rectangle = { x: x / 100, y: y / 100, width: width / 100, height: height / 100 }
  }
  const href = kind === 'uri' ? normalizedPdfUri(url.trim()) : null
  let view: PdfDestination | undefined
  try { view = kind === 'page' && destination.value ? normalizePdfDestination(destination.value) : undefined }
  catch { fieldError.value = '请输入有效的目标位置和区域。'; return }
  const target = kind === 'page' && props.pages.some(page => page.id === pageId) ? { kind, pageId, ...(view ? { destination: view } : {}) } as const
    : kind === 'uri' && href ? { kind, url: href } as const
    : kind !== 'page' && kind !== 'uri' ? { kind: 'named', name: kind } as const : undefined
  if (!target) {
    fieldError.value = kind === 'page' ? '请选择本文档中的页面。' : '请输入有效的 HTTP、HTTPS、邮件或电话链接。'
    return
  }
  fieldError.value = ''
  emit('submit', rectangle, target)
}
</script>

<template>
  <Modal :open="!!request" :title="request?.link ? '编辑链接' : '插入链接'" width="min(480px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed'), disabled: composing }"
    :keyboard="!composing" :mask="{ closable: false }" ok-text="应用" cancel-text="取消" :ok-button-props="{ disabled: composing || locked }"
    destroy-on-hidden @ok="confirm" @cancel="emit('cancel')">
    <Form v-if="request" :model="draft" layout="vertical" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="链接类型" :html-for="`${fieldsId}-kind`"><Select :id="`${fieldsId}-kind`" v-model:value="draft.kind" :options="targetKinds" :virtual="false" /></FormItem>
      <FormItem v-if="draft.kind === 'uri'" label="链接地址">
        <Input v-model:value="draft.url" aria-label="链接地址" placeholder="https://" :maxlength="4096" />
      </FormItem>
      <FormItem v-else-if="draft.kind === 'page'" label="目标页面" :html-for="`${fieldsId}-page`">
        <Select :id="`${fieldsId}-page`" v-model:value="draft.pageId" :options="pageOptions" :virtual="pageOptions.length > 80" show-search option-filter-prop="label" />
      </FormItem>
      <PdfDestinationFields v-if="draft.kind === 'page'" :value="destination" @change="destination = $event" />
      <div v-if="!request.link" class="pdf-link-rectangle" role="group" aria-label="链接区域百分比">
        <FormItem v-for="axis in axes" :key="axis.id" :label="axis.label">
          <InputNumber v-model:value="draft[axis.id]" :aria-label="`${axis.label}百分比`" :min="0" :max="100" :step="1" suffix="%" />
        </FormItem>
      </div>
      <Alert v-if="fieldError || error" type="error" :title="fieldError || error" show-icon />
    </Form>
  </Modal>
</template>

<style scoped>
.pdf-link-rectangle { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 8px; }
.pdf-link-rectangle :deep(.ant-input-number) { width: 100%; }
@media (max-width: 380px) { .pdf-link-rectangle { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
</style>
