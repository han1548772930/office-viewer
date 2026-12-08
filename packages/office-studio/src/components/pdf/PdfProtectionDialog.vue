<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, useId, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, Modal } from 'antdv-next'
import type { PdfProtectionOptions } from '../../api/pdf-facade.ts'
import {
  PDF_READER_PERMISSION_FIELDS, pdfProtectionDraftError, pdfReaderPermissionDraft, type PdfProtectionDraft, type PdfReaderPermissions,
} from './pdf-protection-form.ts'
import type { PdfProtectionMode } from './use-pdf-protection.ts'

const props = defineProps<{
  mode?: PdfProtectionMode
  encrypted: boolean
  readerPermissions?: Readonly<PdfReaderPermissions> | null
  busy: boolean
  error: string
}>()
const emit = defineEmits<{ submit: [options?: PdfProtectionOptions]; close: []; closed: [] }>()
const passwordFields = [
  { key: 'openingPassword', label: '打开密码（可留空）' },
  { key: 'openingConfirmation', label: '确认打开密码' },
  { key: 'ownerPassword', label: '所有者密码' },
  { key: 'ownerConfirmation', label: '确认所有者密码' },
] as const
const id = useId()
const draft = ref<PdfProtectionDraft>(emptyDraft())
const permissions = ref(pdfReaderPermissionDraft())
const editing = ref(false)
const composing = ref(false)
const attempted = ref(false)
const dialogBody = ref<HTMLElement>()
const title = computed(() => props.mode === 'remove' ? '解除 PDF 保护' : props.encrypted ? '更改 PDF 保护' : '设置 PDF 保护')
const appliedPermissions = computed<PdfReaderPermissions>(() => {
  const { annotate, fill, print, highQualityPrint } = permissions.value
  return { ...permissions.value, fill: annotate || fill, highQualityPrint: print && highQualityPrint }
})
const validation = computed(() => attempted.value && !props.busy ? pdfProtectionDraftError(draft.value, appliedPermissions.value) : '')

function emptyDraft(): PdfProtectionDraft {
  return { openingPassword: '', openingConfirmation: '', ownerPassword: '', ownerConfirmation: '' }
}

watch(() => props.mode, async mode => {
  draft.value = emptyDraft()
  permissions.value = pdfReaderPermissionDraft(props.readerPermissions)
  composing.value = false
  attempted.value = false
  editing.value = mode === 'protect'
  if (!mode) return
  await nextTick()
  if (props.mode === mode) dialogBody.value?.querySelector('input')?.focus({ preventScroll: true })
}, { flush: 'sync' })
onBeforeUnmount(() => { draft.value = emptyDraft() })

function confirm(): void {
  if (!props.mode || props.busy || composing.value) return
  if (props.mode === 'remove') { emit('submit'); return }
  attempted.value = true
  if (validation.value) return
  const { openingPassword, ownerPassword } = draft.value
  const options = { openingPassword, ownerPassword, ...appliedPermissions.value }
  draft.value = emptyDraft()
  attempted.value = false
  emit('submit', options)
}
</script>

<template>
  <Modal :open="!!mode" :title="title" width="min(540px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed'), disabled: composing }"
    :mask="{ closable: false }" :keyboard="!composing"
    :ok-button-props="{ loading: busy, disabled: composing }" :cancel-button-props="{ disabled: composing }"
    :ok-text="mode === 'remove' ? '解除并下载' : '加密并下载'" :cancel-text="busy ? '取消处理' : '取消'"
    destroy-on-hidden @ok="confirm" @cancel="() => { if (!composing) emit('close') }">
    <div ref="dialogBody">
      <Form v-if="editing" layout="vertical" :model="draft" :disabled="busy" @finish="confirm"
        @compositionstart="composing = true" @compositionend="composing = false">
        <div class="pdf-protection-fields">
          <FormItem v-for="{ key, label } in passwordFields" :key="key" :html-for="`${id}-${key}`" :label="label">
            <Input.Password :id="`${id}-${key}`" v-model:value="draft[key]" :maxlength="127" autocomplete="new-password" />
          </FormItem>
        </div>
        <FormItem label="允许读者">
          <div class="pdf-protection-permissions" role="group" aria-label="允许读者">
            <Checkbox v-for="{ key, label } in PDF_READER_PERMISSION_FIELDS" :key="key" :checked="appliedPermissions[key]"
              :disabled="busy || (key === 'highQualityPrint' && !permissions.print) || (key === 'fill' && permissions.annotate)"
              @update:checked="value => permissions[key] = value">{{ label }}</Checkbox>
          </div>
        </FormItem>
      </Form>
      <Alert v-else-if="mode === 'remove'" type="warning" show-icon title="下载无需密码且不限制文件权限的副本。" />
      <Alert v-if="validation || error" type="error" show-icon :title="validation || error" />
    </div>
  </Modal>
</template>

<style scoped>
.pdf-protection-fields, .pdf-protection-permissions {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(min(100%, 170px), 1fr));
  column-gap: 12px;
}
.pdf-protection-permissions { row-gap: 8px; }
</style>
