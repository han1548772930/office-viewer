<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Modal, Select, Upload, type UploadFile } from 'antdv-next'
import { ImagePlus } from 'lucide-vue-next'
import { MAX_PDF_IMAGE_BYTES } from '../../features/pdf/pdf-content-object-model.ts'
import { PDF_IMAGE_FILE_ACCEPT } from '../../features/pdf/pdf-image-bytes.ts'

const props = defineProps<{ open: boolean; stamp?: boolean; replace: boolean; busy: boolean; error: string }>()
const emit = defineEmits<{ submit: [file: File, placement: 'center' | 'manual']; cancel: []; closed: [] }>()
const files = ref<UploadFile[]>([])
const placement = ref<'center' | 'manual'>('center')
const file = computed(() => {
  const item = files.value[0]
  return item instanceof File ? item : item?.originFileObj
})
const validation = computed(() => file.value && (!file.value.size || file.value.size > MAX_PDF_IMAGE_BYTES) ? '请选择非空且不超过 16 MiB 的图片。' : '')
watch([() => props.open, () => props.replace], () => { files.value = []; placement.value = 'center' })

function confirm(): void { if (!props.busy && file.value && !validation.value) emit('submit', file.value, placement.value) }
</script>

<template>
  <Modal :open="open" :title="stamp ? '自定义图片图章' : replace ? '替换 PDF 图片' : '插入 PDF 图片'" width="min(450px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed') }" :mask="{ closable: false }"
    :ok-text="stamp ? '插入图章' : replace ? '替换' : placement === 'manual' ? '放置图片' : '插入图片'" :cancel-text="busy ? '取消处理' : '取消'" :ok-button-props="{ loading: busy, disabled: !file || !!validation }"
    destroy-on-hidden @ok="confirm" @cancel="emit('cancel')">
    <Form layout="vertical" @submit.prevent="confirm">
      <FormItem label="AVIF、BMP、GIF、JPEG、PNG 或 WebP 文件" :validate-status="validation ? 'error' : undefined" :help="validation || undefined">
        <Upload v-model:file-list="files" :accept="PDF_IMAGE_FILE_ACCEPT" :max-count="1" :before-upload="() => false" :disabled="busy" list-type="text">
          <Button :disabled="busy"><template #icon><ImagePlus :size="16" /></template>选择图片</Button>
        </Upload>
      </FormItem>
      <FormItem v-if="!replace && !stamp" label="放置方式">
        <Select v-model:value="placement" aria-label="放置方式" :disabled="busy"
          :options="[{ value: 'center', label: '居中插入' }, { value: 'manual', label: '在页面上拖框放置' }]" />
      </FormItem>
      <Alert v-if="error" type="error" :title="error" show-icon />
    </Form>
  </Modal>
</template>
