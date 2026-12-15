<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, InputNumber, Modal, Select } from 'antdv-next'
import type { PdfOutlineChange } from '../../api/pdf-facade.ts'
import type { PdfNamedNavigation } from '../../features/pdf/pdf-link-model.ts'
import type { PdfOutlineEntry } from '../../features/pdf/pdf-native-client.ts'
import { pdfPageCaption } from '../../features/pdf/pdf-page-labels.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { normalizePdfDestination, type PdfDestination } from '../../features/pdf/pdf-destination.ts'
import PdfDestinationFields from './PdfDestinationFields.vue'

export interface PdfOutlineEditRequest {
  readonly mode: 'add' | 'edit' | 'move'
  readonly id: string
  readonly entry?: PdfOutlineEntry
  readonly parentId?: string | null
  readonly pageId?: string
}
const props = defineProps<{ request?: PdfOutlineEditRequest; entries: readonly PdfOutlineEntry[]; pages: readonly PdfPage[]; pageLabels?: readonly string[]; busy: boolean; disabled?: boolean; error: string }>()
const emit = defineEmits<{ submit: [change: PdfOutlineChange]; close: []; closed: [] }>()
const fieldsId = useId()
const draft = ref({ title: '', pageId: '', parentId: '', position: 1 as number | null, expanded: false })
const composing = ref(false), validation = ref('')
const destination = ref<PdfDestination>()
const navigation = ref<PdfNamedNavigation>()
const navigationOptions = [{ label: '首页', value: 'first' }, { label: '末页', value: 'last' },
  { label: '上一页', value: 'previous' }, { label: '下一页', value: 'next' }]
const title = computed(() => props.request?.mode === 'move' ? '移动书签' : props.request?.mode === 'edit' ? '编辑书签' : '添加书签')
const pageOptions = computed(() => [{ label: '无目标', value: '' }, ...props.pages.map((page, index) => ({ label: pdfPageCaption(page, index, props.pageLabels).title, value: page.id }))])
const parentOptions = computed(() => {
  const rejected = new Set<string>(), levels = new Map<string, number>()
  const request = props.request
  if (request?.mode === 'move') rejected.add(request.id)
  const options = [{ label: '顶层', value: '' }]
  for (const entry of props.entries) {
    if (rejected.has(entry.id) || entry.parentId && rejected.has(entry.parentId)) { rejected.add(entry.id); continue }
    const level = entry.parentId ? (levels.get(entry.parentId) ?? 0) + 1 : 0
    levels.set(entry.id, level)
    options.push({ value: entry.id, label: '　'.repeat(Math.min(6, level)) + entry.title })
  }
  return options
})

function siblings(parentId: string, excluding?: string): readonly PdfOutlineEntry[] {
  return props.entries.filter(entry => (entry.parentId ?? '') === parentId && entry.id !== excluding)
}

const lastPosition = computed(() => siblings(draft.value.parentId, props.request?.mode === 'move' ? props.request.id : undefined).length + 1)
watch(() => props.request, request => {
  if (!request) return
  const entry = request.entry
  const parentId = request.mode === 'add' ? request.parentId ?? '' : entry?.parentId ?? ''
  const position = request.mode === 'move' ? siblings(parentId).findIndex(item => item.id === request.id) + 1 : siblings(parentId).length + 1
  draft.value = { title: entry?.title ?? '', pageId: entry ? entry.pageId ?? '' : request.pageId ?? '', parentId, position, expanded: entry?.expanded ?? false }
  validation.value = ''
  composing.value = false
  destination.value = entry?.destination
  navigation.value = entry?.navigation
})

function selectParent(value: unknown): void {
  draft.value.parentId = String(value ?? '')
  draft.value.position = lastPosition.value
}

function confirm(): void {
  const request = props.request, value = draft.value
  if (!request || composing.value || props.busy || props.disabled) return
  const { id, mode, entry } = request
  const parentId = value.parentId || null, pageId = navigation.value ? null : value.pageId || null
  if (mode !== 'move' && (!value.title.trim() || new TextEncoder().encode(value.title).byteLength > 16_384)) {
    validation.value = '请输入有效的书签标题。'
    return
  }
  if (mode !== 'edit' && (value.position == null || !Number.isSafeInteger(value.position) || value.position < 1 || value.position > lastPosition.value
    || !parentOptions.value.some(option => option.value === value.parentId))) { validation.value = '请选择有效的书签位置。'; return }
  validation.value = ''
  let view: PdfDestination | undefined
  try { view = pageId && destination.value ? normalizePdfDestination(destination.value) : undefined }
  catch { validation.value = '请输入有效的目标位置和区域。'; return }
  if (mode === 'edit' && entry) {
    const changedView = pageId !== null && JSON.stringify(entry.destination) !== JSON.stringify(view)
    const patch = { ...(entry.title === value.title ? {} : { title: value.title }),
      ...(navigation.value ? (entry.navigation === navigation.value ? {} : { navigation: navigation.value })
        : !entry.navigation && entry.pageId === pageId && !changedView ? {} : { pageId, ...(view ? { destination: view } : {}) }),
      ...(entry.expanded === value.expanded ? {} : { expanded: value.expanded }) }
    if (Object.keys(patch).length) emit('submit', { kind: 'update', id, ...patch })
    else emit('close')
  } else if (mode === 'move') emit('submit', { kind: 'move', id, parentId, index: (value.position ?? 1) - 1 })
  else emit('submit', { kind: 'add', id, parentId, index: (value.position ?? 1) - 1, title: value.title, pageId, expanded: value.expanded,
    ...(navigation.value ? { navigation: navigation.value } : {}), ...(view ? { destination: view } : {}) })
}
</script>

<template>
  <Modal :open="!!request" :title="title" width="min(455px, calc(100vw - 24px))" :focusable="{ focusTriggerAfterClose: false }"
    :closable="{ afterClose: () => emit('closed'), disabled: composing }" :keyboard="!composing" :mask="{ closable: false }"
    :ok-button-props="{ loading: busy, disabled: composing || disabled }" :cancel-button-props="{ disabled: composing }"
    ok-text="应用书签设置" :cancel-text="busy ? '取消处理' : '取消'" destroy-on-hidden @ok="confirm" @cancel="() => { if (!composing) emit('close') }">
    <Form v-if="request" layout="vertical" :model="draft" :disabled="busy || disabled" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <template v-if="request.mode !== 'move'">
        <FormItem label="标题" required><Input v-model:value="draft.title" :maxlength="16384" aria-label="书签标题" /></FormItem>
        <FormItem label="翻页动作" :html-for="`${fieldsId}-navigation`">
          <Select :id="`${fieldsId}-navigation`" v-model:value="navigation" :options="navigationOptions" placeholder="指定页面或无目标" allow-clear :virtual="false" />
        </FormItem>
        <FormItem v-if="!navigation" label="目标页面" :html-for="`${fieldsId}-page`"><Select :id="`${fieldsId}-page`" v-model:value="draft.pageId"
          :options="pageOptions" :virtual="pageOptions.length > 80" show-search option-filter-prop="label" /></FormItem>
        <FormItem><Checkbox v-model:checked="draft.expanded">打开时展开</Checkbox></FormItem>
        <PdfDestinationFields v-if="!navigation && draft.pageId" :value="destination" @change="destination = $event" />
      </template>
      <template v-if="request.mode !== 'edit'">
        <FormItem label="父书签" :html-for="`${fieldsId}-parent`"><Select :id="`${fieldsId}-parent`" :value="draft.parentId"
          :options="parentOptions" :virtual="parentOptions.length > 80" show-search option-filter-prop="label" @update:value="selectParent" /></FormItem>
        <FormItem label="同级顺序"><InputNumber v-model:value="draft.position" :min="1" :max="lastPosition" :precision="0" aria-label="同级顺序" /></FormItem>
      </template>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
    </Form>
  </Modal>
</template>
