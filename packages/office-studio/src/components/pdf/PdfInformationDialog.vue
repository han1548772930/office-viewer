<script setup lang="ts">
import { computed, nextTick, ref, watch } from 'vue'
import { Alert, Button, Descriptions, DescriptionsItem, Form, FormItem, Input, Modal, Space } from 'antdv-next'
import type { FPdf, PdfMetadataPatch } from '../../api/pdf-facade.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { PDF_READER_PERMISSION_FIELDS } from './pdf-protection-form.ts'

const props = defineProps<{
  open: boolean
  name: string
  information: ReturnType<FPdf['getInformation']> | undefined
  page: PdfPage | undefined
  editable: boolean
  busy: boolean
  error: string
}>()
const emit = defineEmits<{ close: []; closed: []; submit: [patch: PdfMetadataPatch] }>()
const fields = [{ key: 'title', label: '标题' }, { key: 'subject', label: '主题' }, { key: 'author', label: '作者' }, { key: 'keywords', label: '关键字' }] as const
type Field = typeof fields[number]['key']
const draft = ref<Record<Field, string>>({ title: '', subject: '', author: '', keywords: '' })
const editing = ref(false), composing = ref(false)
const firstField = ref<{ focus(options?: { preventScroll?: boolean }): void }>()
const editControl = ref<{ focus(options?: { preventScroll?: boolean }): void }>()
const fieldError = ref('')
const patch = computed<PdfMetadataPatch>(() => Object.fromEntries(fields.filter(({ key }) => draft.value[key] !== (props.information?.source?.[key] ?? ''))
  .map(({ key }) => [key, draft.value[key]])))

watch([() => props.open, () => props.information, () => props.editable], ([open, , editable], previous) => {
  const restore = open && editable && editing.value && !!previous?.[0]
  editing.value = false
  composing.value = false
  fieldError.value = ''
  if (restore) void nextTick(() => editControl.value?.focus({ preventScroll: true }))
})

function edit(): void {
  if (!props.editable || props.busy) return
  const source = props.information?.source
  draft.value = { title: source?.title ?? '', subject: source?.subject ?? '', author: source?.author ?? '', keywords: source?.keywords ?? '' }
  editing.value = true
  void nextTick(() => firstField.value?.focus({ preventScroll: true }))
}

function confirm(): void {
  if (!editing.value || !props.editable || props.busy || composing.value || !Object.keys(patch.value).length) return
  const encoder = new TextEncoder()
  if (Object.values(patch.value).some(value => value && encoder.encode(value).byteLength > 16_384)) {
    fieldError.value = '单项文档属性不能超过 16 KiB。'
    return
  }
  fieldError.value = ''
  emit('submit', patch.value)
}

const format = new Intl.NumberFormat(undefined, { maximumFractionDigits: 2 })
const count = computed(() => props.information ? format.format(props.information.pageCount) : '')
const pageSize = computed(() => {
  const info = props.information
  if (!info) return ''
  const width = props.page?.width ?? info.width
  const height = props.page?.height ?? info.height
  const rotated = !!props.page && props.page.rotation % 180 !== 0
  return `${format.format(rotated ? height : width)} × ${format.format(rotated ? width : height)} pt`
})

function yesNo(value: boolean | null | undefined): string | undefined {
  if (typeof value === 'boolean') return value ? '是' : '否'
}

// The File/Document Information panel in ONLYOFFICE web-apps f79972a4
// uses the native PDF's read-only properties (FileMenuPanels.js:1179 and :1684).
const rows = computed(() => {
  const source = props.information?.source
  const reader = source?.readerPermissions
  const allowed = reader && PDF_READER_PERMISSION_FIELDS.filter(({ key }) => reader[key]).map(({ label }) => label)
  return [
    { title: '文件名', value: props.name },
    { title: '页数', value: count.value },
    { title: '当前页尺寸', value: pageSize.value },
    { title: 'PDF 版本', value: source?.version },
    { title: '源文件大小', value: source && `${format.format(source.byteLength)} 字节` },
    { title: '标题', value: source?.title },
    { title: '主题', value: source?.subject },
    { title: '作者', value: source?.author },
    { title: '关键字', value: source?.keywords },
    { title: '创建应用', value: source?.creator },
    { title: 'PDF 生成程序', value: source?.producer },
    { title: '创建时间', value: source?.creationDate },
    { title: '修改时间', value: source?.modificationDate },
    { title: '含结构标签', value: yesNo(source?.tagged) },
    { title: '快速网页查看', value: yesNo(source?.fastWebView) },
    { title: '含数字签名', value: yesNo(source?.signed) },
    { title: '密码保护', value: source?.permissions ? '已加密' : props.information && '未加密' },
    { title: '当前凭据', value: source?.permissions && (source.permissions.owner ? '所有者' : '读者') },
    { title: '读者权限', value: allowed && (allowed.join('、') || '仅查看') },
  ].filter(row => row.value != null && row.value !== '')
})
</script>

<template>
  <Modal :open="open" title="文档信息" width="min(580px, calc(100vw - 24px))" :mask="{ closable: !editing }"
    :keyboard="!composing" :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed'), disabled: composing }" @cancel="emit('close')">
    <Descriptions v-if="!editing" class="pdf-information" :column="1" size="small">
      <DescriptionsItem v-for="row in rows" :key="row.title" :label="row.title">{{ row.value }}</DescriptionsItem>
    </Descriptions>
    <Form v-else :model="draft" layout="vertical" :disabled="busy" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="标题"><Input ref="firstField" v-model:value="draft.title" aria-label="标题" :maxlength="16384" /></FormItem>
      <FormItem v-for="field in fields.slice(1)" :key="field.key" :label="field.label">
        <Input v-model:value="draft[field.key]" :aria-label="field.label" :maxlength="16384" />
      </FormItem>
      <Alert v-if="fieldError || error" type="error" :title="fieldError || error" show-icon />
    </Form>
    <template #footer>
      <Space>
        <Button :disabled="composing" @click="emit('close')">{{ busy ? '取消处理' : '关闭' }}</Button>
        <Button v-if="editing" type="primary" :loading="busy" :disabled="composing || !Object.keys(patch).length" @click="confirm">应用属性</Button>
        <Button v-else-if="editable" ref="editControl" type="primary" @click="edit">编辑属性</Button>
      </Space>
    </template>
  </Modal>
</template>

<style scoped>
.pdf-information { overflow-wrap: anywhere; }
</style>
