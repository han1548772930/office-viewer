<script setup lang="ts">
import { ref, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, Modal } from 'antdv-next'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { pdfPageFilePlan } from './pdf-page-file-plan.ts'

const props = defineProps<{ mode?: 'range' | 'apply'; pages: readonly PdfPage[]; pageId: string; marks: number; canRemoveAnnotations: boolean; areasOnly?: boolean; busy: boolean; error: string }>()
const emit = defineEmits<{ range: [pageIds: readonly string[]]; apply: [removeCoveredAnnotations: boolean, removeIntersectingObjects: boolean]; close: []; closed: [] }>()
const removeCoveredAnnotations = ref(false)
const removeIntersectingObjects = ref(false)
watch(() => props.areasOnly, enabled => { if (!enabled) removeIntersectingObjects.value = false })
watch(() => props.canRemoveAnnotations, enabled => { if (!enabled) removeCoveredAnnotations.value = false })
const ranges = ref(''), validation = ref(''), composing = ref(false)
watch(() => props.mode, mode => {
  removeCoveredAnnotations.value = false
  removeIntersectingObjects.value = false
  if (!mode) return
  composing.value = false
  ranges.value = props.pages.length > 1 ? `1-${props.pages.length}` : '1'
  validation.value = ''
})

function confirm(): void {
  if (props.busy || composing.value) return
  if (props.mode === 'apply') {
    emit('apply', props.canRemoveAnnotations && removeCoveredAnnotations.value, !!props.areasOnly && removeIntersectingObjects.value)
    return
  }
  if (props.mode !== 'range') return
  try {
    const [pageIds] = pdfPageFilePlan(props.pages, props.pageId, { scope: 'custom', ranges: ranges.value })
    if (pageIds) emit('range', pageIds)
  } catch (reason) { validation.value = reason instanceof Error ? reason.message : '页码范围无效。' }
}
</script>

<template>
  <Modal :open="!!mode" :title="mode === 'apply' ? '应用脱敏' : '标记页码范围'" width="min(465px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed'), disabled: composing }" :keyboard="!composing"
    :mask="{ closable: false }" :ok-button-props="{ loading: busy, danger: mode === 'apply', disabled: composing }"
    :cancel-button-props="{ disabled: composing }"
    :ok-text="mode === 'apply' ? '确认应用' : '标记页面'" :cancel-text="busy ? '取消处理' : '取消'"
    destroy-on-hidden @ok="confirm" @cancel="() => { if (!composing) emit('close') }">
    <Form v-if="mode === 'apply'" layout="vertical" @submit.prevent="confirm">
      <Alert type="warning" show-icon :title="`移除 ${marks} 个标记区域的内容`" />
      <FormItem v-if="areasOnly" extra="相交的可编辑文字、图片和形状将整件删除，包括标记框外的部分。">
        <Checkbox v-model:checked="removeIntersectingObjects" :disabled="busy">整件移除相交对象</Checkbox>
      </FormItem>
      <FormItem extra="批注及其回复必须全部被覆盖。部分覆盖、锁定或无法核实的批注会阻止应用。">
        <Checkbox v-model:checked="removeCoveredAnnotations" :disabled="busy || !canRemoveAnnotations">同时移除完整覆盖的批注</Checkbox>
      </FormItem>
    </Form>
    <Form v-else-if="mode === 'range'" layout="vertical" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="页码"><Input v-model:value="ranges" aria-label="脱敏页码" :maxlength="2048" placeholder="1,3-5" /></FormItem>
    </Form>
    <Alert v-if="error || validation" type="error" show-icon :title="error || validation" />
  </Modal>
</template>
