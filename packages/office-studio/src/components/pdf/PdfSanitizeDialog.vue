<script setup lang="ts">
import { computed, reactive, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Modal } from 'antdv-next'
import type { PdfSanitizeSelection } from './use-pdf-sanitize.ts'

const props = defineProps<{ open: boolean; busy: boolean; error: string }>()
const emit = defineEmits<{ submit: [selection: PdfSanitizeSelection]; close: []; closed: [] }>()
const types = [{ key: 'metadata', label: '文档元数据' }, { key: 'attachments', label: '文件附件' },
  { key: 'annotations', label: '批注' }, { key: 'forms', label: '表单字段' },
  { key: 'croppedContent', label: '页面裁剪框外的正文' }, { key: 'croppedImagePixels', label: '可编辑图片裁剪框外的像素' },
  { key: 'nativeCroppedImagePixels', label: '原生页面图片矩形裁剪框外的像素' },
  { key: 'hiddenLayers', label: '默认隐藏的图层' }] as const
const selection = reactive<PdfSanitizeSelection>({ metadata: false, annotations: false, attachments: false, forms: false, croppedContent: false, croppedImagePixels: false, nativeCroppedImagePixels: false, hiddenLayers: false })
const canSubmit = computed(() => types.some(({ key }) => selection[key]))
watch(() => props.open, open => { if (open) for (const { key } of types) selection[key] = false })

function confirm(): void { if (props.open && !props.busy && canSubmit.value) emit('submit', { ...selection }) }
</script>

<template>
  <Modal :open="open" title="清理 PDF 副本" width="min(430px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed') }" :mask="{ closable: false }"
    :ok-button-props="{ loading: busy, disabled: !canSubmit }" ok-text="清理并下载" :cancel-text="busy ? '取消清理' : '取消'"
    destroy-on-hidden @ok="confirm" @cancel="emit('close')">
    <!-- Retained PDF cleanup options use the shared themed Form/Modal pattern. -->
    <Form layout="vertical" :model="selection" :disabled="busy" @submit.prevent="confirm">
      <FormItem v-for="{ key, label } in types" :key="key"><Checkbox v-model:checked="selection[key]">{{ label }}</Checkbox></FormItem>
      <Alert v-if="selection.croppedContent" type="warning" show-icon title="副本会永久移除页面裁剪框外的正文，边缘文字可能整字移除。图片自身的裁剪区域不在此项范围内。" />
      <Alert v-if="selection.croppedImagePixels" type="warning" show-icon title="副本会清除可编辑图片完全裁掉的像素，保留部分可见的边缘像素。锁定图片或同一原图有不同裁剪区域时会中止导出。" />
      <Alert v-if="selection.nativeCroppedImagePixels" type="warning" show-icon title="仅处理页面直接绘制的原生图片，保留部分可见的像素。放大时裁剪边缘的颜色可能变化。嵌套图形、复杂裁剪、共享冲突或不支持的编码会中止导出。" />
      <Alert v-if="selection.hiddenLayers" type="warning" show-icon title="按文件的默认图层配置清理副本。动态显隐和无法分离的共享内容会中止导出。" />
      <Alert v-if="error" type="error" :title="error" show-icon />
    </Form>
  </Modal>
</template>
