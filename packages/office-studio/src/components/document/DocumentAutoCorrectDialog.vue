<script setup lang="ts">
import { Alert, Form, FormItem, Input, Modal, Switch } from 'antdv-next'
import { ref, shallowRef, watch } from 'vue'
import type { FDocument } from '../../api/facade'
import { normalizeDocumentAutoCorrectSettings, type DocumentAutoCorrectSettings } from '../../features/document/model/document-auto-correct'

const props = defineProps<{ open: boolean; documentApi?: FDocument; readOnly?: boolean }>()
const emit = defineEmits<{ 'update:open': [value: boolean] }>()
const draft = shallowRef<DocumentAutoCorrectSettings>()
const replacements = ref(''), exceptions = ref(''), error = ref('')
let revision: number | undefined
const switches = [
  ['autoHyperlinks', '键入地址后自动创建链接'],
  ['smartQuotes', '直引号转换为弯引号'], ['hyphens', '双连字符转换为长破折号'],
  ['doubleSpacePeriod', '连续两个空格插入句号'], ['capitalizeSentences', '句首字母大写'],
] as const

watch(() => [props.open, props.documentApi], () => {
  error.value = ''; draft.value = undefined; revision = undefined
  if (!props.open || !props.documentApi) return
  try {
    revision = props.documentApi.getModelRevision()
    const settings = props.documentApi.getAutoCorrectSettings()
    draft.value = settings
    replacements.value = settings.replacements.map(row => `${row.from}=${row.to}`).join('\n')
    exceptions.value = settings.sentenceExceptions.join('\n')
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}, { immediate: true })
function update<K extends keyof DocumentAutoCorrectSettings>(key: K, value: DocumentAutoCorrectSettings[K]): void {
  if (draft.value) draft.value = { ...draft.value, [key]: value }
}
function save(): void {
  if (!draft.value || !props.documentApi || revision === undefined || props.readOnly) return
  error.value = ''
  try {
    const settings = normalizeDocumentAutoCorrectSettings({ ...draft.value,
      replacements: replacements.value.split(/\r?\n/u).filter(row => row.trim()).map(row => {
        const split = row.indexOf('=')
        if (split === -1) throw new TypeError('替换词条请按“原词=替换文字”填写。')
        return { from: row.slice(0, split).trim(), to: row.slice(split + 1) }
      }),
      sentenceExceptions: exceptions.value.split(/\r?\n/u).map(row => row.trim()).filter(Boolean),
    })
    props.documentApi.setAutoCorrectSettings(settings, revision)
    emit('update:open', false)
  } catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
}
</script>

<template>
  <Modal :open="open" title="自动更正选项" destroy-on-hidden :ok-button-props="{ disabled: readOnly || !draft }"
    @ok="save" @cancel="emit('update:open', false)">
    <Alert v-if="error" type="error" :message="error" show-icon />
    <Form v-if="draft" :model="draft" layout="vertical" :disabled="readOnly" @finish="save">
      <FormItem label="校对语言">
        <Input :value="draft.locale" placeholder="en-US" aria-label="校对语言" :maxlength="48" @update:value="update('locale', $event)" />
      </FormItem>
      <FormItem v-for="[key, label] in switches" :key="key" :label="label">
        <Switch :checked="draft[key] ?? false" :aria-label="label" @update:checked="update(key, $event === true)" />
      </FormItem>
      <FormItem label="键入时替换" extra="每行填写一条，例如 teh=the。">
        <Input.TextArea v-model:value="replacements" aria-label="键入时替换" :auto-size="{ minRows: 2, maxRows: 6 }" :maxlength="200000" />
      </FormItem>
      <FormItem label="句首大写例外" extra="每行填写一个带句点的缩写，例如 Dr.。">
        <Input.TextArea v-model:value="exceptions" aria-label="句首大写例外" :auto-size="{ minRows: 2, maxRows: 6 }" :maxlength="10000" />
      </FormItem>
    </Form>
  </Modal>
</template>
