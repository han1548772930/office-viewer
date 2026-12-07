<script setup lang="ts">
import { Alert, Button, Checkbox, Form, FormItem, Input, Modal, Select, Upload } from 'antdv-next'
import { computed, onBeforeUnmount, ref, shallowRef, useId, watch } from 'vue'
import type { DocumentComparisonGranularity, DocumentComparisonMode, DocumentComparisonResult, DocumentComparisonSource } from '../../api/document-comparison-commands'
import type { FDocument } from '../../api/facade'

const props = defineProps<{ mode?: DocumentComparisonMode; documentApi?: FDocument; expectedRevision?: number; disabled?: boolean; existingChanges?: boolean }>()
const emit = defineEmits<{ close: []; completed: [result: DocumentComparisonResult] }>()
const formId = useId()
type SourceKind = 'file' | 'url' | 'storage'
const localFile = shallowRef<File>(), kind = ref<SourceKind>('file'), url = ref('')
const granularity = ref<DocumentComparisonGranularity>('word'), reviewer = ref('')
const acceptExisting = ref(false), busy = ref(false), error = ref(''), progress = ref('')
const needsConfirmation = computed(() => props.mode === 'compare' && props.existingChanges)
const storageAvailable = computed(() => !!props.mode && (props.documentApi?.hasDocumentComparisonStorage() ?? false))
const sourceOptions = computed(() => [{ value: 'file', label: '本地文件' }, { value: 'url', label: '文档地址' },
  ...(storageAvailable.value ? [{ value: 'storage', label: '宿主存储' }] : [])])
const source = computed<DocumentComparisonSource | undefined>(() => kind.value === 'url' ? url.value.trim() || undefined
  : kind.value === 'storage' ? storageAvailable.value ? { kind: 'storage' } : undefined : localFile.value)
const ready = computed(() => !props.disabled && !!source.value && (!needsConfirmation.value || acceptExisting.value))
const granularityOptions = [{ value: 'word', label: '按词' }, { value: 'character', label: '按字符' }]
let request: AbortController | undefined

function reset(): void {
  request?.abort(); request = undefined
  localFile.value = undefined; kind.value = 'file'; url.value = ''; granularity.value = 'word'; reviewer.value = ''; acceptExisting.value = false
  busy.value = false; error.value = ''; progress.value = ''
}
function close(): void { reset(); emit('close') }
watch(() => [props.mode, props.documentApi], reset)
watch(kind, () => { error.value = '' })
onBeforeUnmount(reset)
function choose(file: File): false {
  if (!busy.value && !props.disabled) {
    const valid = /\.docx$/i.test(file.name)
    localFile.value = valid ? file : undefined
    error.value = valid ? '' : '请选择 DOCX 文档。'
  }
  return false
}
async function apply(): Promise<void> {
  const api = props.documentApi, selected = source.value, mode = props.mode
  if (!api || !selected || !mode || !ready.value || busy.value) return
  if (props.expectedRevision !== api.getModelRevision()) { error.value = '原稿已更改，请关闭后重新打开。'; return }
  const controller = new AbortController(); request = controller; busy.value = true; error.value = ''; progress.value = ''
  try {
    const options = { granularity: granularity.value, reviewer: reviewer.value, acceptExistingChanges: acceptExisting.value,
      expectedRevision: props.expectedRevision, signal: controller.signal, onProgress: ({ message }: { message: string }) => {
        if (request === controller) progress.value = message
      } }
    const result = await (mode === 'compare' ? api.compareDocument(selected, options) : api.combineDocument(selected, options))
    if (request !== controller || props.documentApi !== api) return
    if (result === false) return
    emit('completed', result); close()
  } catch (cause) {
    if (request === controller) error.value = cause instanceof Error ? cause.message : String(cause)
  } finally {
    if (request === controller) { request = undefined; busy.value = false; progress.value = '' }
  }
}
</script>

<template>
  <Modal :open="!!mode" :title="mode === 'combine' ? '合并文档修订' : '比较文档'" :ok-text="mode === 'combine' ? '合并' : '比较'"
    cancel-text="取消" :mask="{ enabled: true, closable: !busy }" :confirm-loading="busy" :ok-button-props="{ disabled: !ready }" destroy-on-hidden @ok="apply" @cancel="close">
    <p v-if="mode === 'combine'">保留两份文档已有修订的作者，并将其余正文差异标为待处理的修订。</p>
    <p v-else>比较两份文档的最终正文，将差异标为待接受或拒绝的修订。</p>
    <p>支持结构和设置相同的 DOCX 正文及表格单元格中的文字差异；字段和段落、表格结构变化暂不支持。</p>
    <Form layout="vertical">
      <FormItem label="修订稿来源" :html-for="`${formId}-source`">
        <Select :id="`${formId}-source`" v-model:value="kind" :options="sourceOptions" :disabled="disabled || busy" />
      </FormItem>
      <FormItem v-if="kind === 'file'" label="修订稿" :extra="localFile?.name">
        <Upload accept=".docx" :show-upload-list="false" :before-upload="choose" :disabled="disabled || busy">
          <Button :disabled="disabled || busy">选择 DOCX 文件</Button>
        </Upload>
      </FormItem>
      <FormItem v-else-if="kind === 'url'" label="修订稿地址" :html-for="`${formId}-url`" extra="地址必须允许当前工作台读取文件。">
        <Input :id="`${formId}-url`" v-model:value="url" :disabled="disabled || busy" placeholder="https://…" />
      </FormItem>
      <FormItem v-else label="修订稿">
        <span>确认后从宿主存储选择 DOCX 文件。</span>
      </FormItem>
      <FormItem label="比较单位" :html-for="`${formId}-granularity`">
        <Select :id="`${formId}-granularity`" v-model:value="granularity" :options="granularityOptions" :disabled="disabled || busy" />
      </FormItem>
      <FormItem label="新增修订的作者（可选）" :html-for="`${formId}-reviewer`">
        <Input :id="`${formId}-reviewer`" v-model:value="reviewer" :maxlength="128" :disabled="disabled || busy" />
      </FormItem>
      <FormItem v-if="needsConfirmation">
        <Checkbox v-model:checked="acceptExisting" :disabled="disabled || busy">接受原稿已有的修订后再比较</Checkbox>
      </FormItem>
    </Form>
    <Alert v-if="error" :message="error" type="error" show-icon />
    <Alert v-else-if="busy && progress" :message="progress" type="info" show-icon />
  </Modal>
</template>
