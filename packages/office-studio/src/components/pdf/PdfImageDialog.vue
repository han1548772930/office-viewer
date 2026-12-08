<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Modal, Upload, type UploadFile } from 'antdv-next'
import { ImagePlus } from 'lucide-vue-next'
import { MAX_PDF_IMAGE_BYTES } from '../../features/pdf/pdf-content-object-model.ts'

const props = defineProps<{ open: boolean; replace: boolean; busy: boolean; error: string }>()
const emit = defineEmits<{ submit: [file: File]; cancel: []; closed: [] }>()
const files = ref<UploadFile[]>([])
const file = computed(() => {
  const item = files.value[0]
  return item instanceof File ? item : item?.originFileObj
})
const validation = computed(() => file.value && (!file.value.size || file.value.size > MAX_PDF_IMAGE_BYTES) ? '请选择非空且不超过 16 MiB 的图片。' : '')
watch([() => props.open, () => props.replace], () => { files.value = [] })

function confirm(): void { if (!props.busy && file.value && !validation.value) emit('submit', file.value) }
</script>

<template>
  <Modal :open="open" :title="replace ? '替换 PDF 图片' : '插入 PDF 图片'" width="min(450px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed') }" :mask="{ closable: false }"
    :ok-text="replace ? '替换' : '放置图片'" :cancel-text="busy ? '取消处理' : '取消'" :ok-button-props="{ loading: busy, disabled: !file || !!validation }"
    destroy-on-hidden @ok="confirm" @cancel="emit('cancel')">
    <Form layout="vertical" @submit.prevent="confirm">
      <FormItem label="JPEG 或 PNG 文件" :validate-status="validation ? 'error' : undefined" :help="validation || undefined">
        <Upload v-model:file-list="files" accept=".jpg,.jpeg,.png,image/jpeg,image/png" :max-count="1" :before-upload="() => false" :disabled="busy" list-type="text">
          <Button :disabled="busy"><template #icon><ImagePlus :size="16" /></template>选择图片</Button>
        </Upload>
      </FormItem>
      <Alert v-if="error" type="error" :title="error" show-icon />
    </Form>
  </Modal>
</template>
