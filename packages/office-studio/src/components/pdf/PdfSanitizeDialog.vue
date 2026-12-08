<script setup lang="ts">
import { computed, reactive, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Modal } from 'antdv-next'
import type { PdfSanitizeSelection } from './use-pdf-sanitize.ts'

const props = defineProps<{ open: boolean; busy: boolean; error: string }>()
const emit = defineEmits<{ submit: [selection: PdfSanitizeSelection]; close: []; closed: [] }>()
const types = [{ key: 'metadata', label: '文档元数据' }, { key: 'attachments', label: '文件附件' },
  { key: 'annotations', label: '批注' }, { key: 'forms', label: '表单字段' }] as const
const selection = reactive<PdfSanitizeSelection>({ metadata: false, annotations: false, attachments: false, forms: false })
const canSubmit = computed(() => types.some(({ key }) => selection[key]))
watch(() => props.open, open => { if (open) for (const { key } of types) selection[key] = false })

function confirm(): void { if (props.open && !props.busy && canSubmit.value) emit('submit', { ...selection }) }
</script>

<template>
  <Modal :open="open" title="清理 PDF 副本" width="min(430px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed') }" :mask="{ closable: false }"
    :ok-button-props="{ loading: busy, disabled: !canSubmit }" ok-text="清理并下载" :cancel-text="busy ? '取消清理' : '取消'"
    destroy-on-hidden @ok="confirm" @cancel="emit('close')">
    <!-- web-apps f79972a4 RemoveMetaDlg.js exposes separate checkboxes for metadata, attachments, annotations and forms. -->
    <Form layout="vertical" :model="selection" :disabled="busy" @submit.prevent="confirm">
      <FormItem v-for="{ key, label } in types" :key="key"><Checkbox v-model:checked="selection[key]">{{ label }}</Checkbox></FormItem>
      <Alert v-if="error" type="error" :title="error" show-icon />
    </Form>
  </Modal>
</template>
