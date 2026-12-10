<script setup lang="ts">
import { Alert, Button, Card, Form, FormItem, InputNumber, Select, Switch } from 'antdv-next'
import { computed, inject, ref, watch } from 'vue'
import { X } from 'lucide-vue-next'
import type { DocumentSectionBreakType, DocumentSectionSetup } from '../../domain/model.ts'
import { documentSectionSettingsDelta, validateDocumentSectionSetupPatch } from '../../features/document/services/document-settings.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { cloneModel } from '../../domain/serialization'
import { documentSectionColumns } from '../../features/document/model/document-section-columns'

const props = withDefaults(defineProps<{ open: boolean; sectionId: string; setup: DocumentSectionSetup; sectionOptions?: Array<{ label: string; value: string }> }>(), { sectionOptions: () => [] })
const emit = defineEmits<{ 'update:open': [open: boolean]; apply: [sectionId: string, patch: Partial<DocumentSectionSetup>]; selectSection: [sectionId: string] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const draft = ref(cloneModel(props.setup))
const error = ref('')
function onPanelKeydown(event: KeyboardEvent) {
  if (event.key !== 'Escape' || event.isComposing || event.keyCode === 229 || event.defaultPrevented) return
  if (event.target instanceof Element && event.target.closest('[aria-expanded="true"]')) return
  event.preventDefault(); event.stopPropagation(); emit('update:open', false)
}
const orientations = computed(() => (['portrait', 'landscape'] as const).map(value => ({ value, label: t(`doc.section-settings.orientation.${value}`, value) })))
const separators = computed(() => (['none', 'line'] as const).map(value => ({ value, label: t(`doc.section-settings.separator.${value}`, value) })))
const sectionStarts = computed(() => ([
  ['unspecified', 'unspecified'],
  ['continuous', 'continuous'], ['nextColumn', 'next-column'], ['nextPage', 'next-page'], ['evenPage', 'even-page'], ['oddPage', 'odd-page'],
] as const).map(([value, label]) => ({ value, label: t(`doc.section-settings.start.${label}`, label) })))
const sectionStartValue = computed({
  get: () => draft.value.sectionStart ?? 'unspecified',
  set: (value: string) => { draft.value.sectionStart = value as DocumentSectionBreakType },
})
const orientationValue = computed({
  get: () => draft.value.orientation ?? ((draft.value.width ?? 0) > (draft.value.height ?? 0) ? 'landscape' : 'portrait'),
  set: (orientation: 'portrait' | 'landscape') => {
    const previous = draft.value.orientation ?? ((draft.value.width ?? 0) > (draft.value.height ?? 0) ? 'landscape' : 'portrait')
    if (orientation === previous) return
    draft.value = { ...draft.value, orientation, width: draft.value.height, height: draft.value.width }
  },
})

const equalColumns = computed({
  get: () => !draft.value.columnProperties,
  set: (equal: boolean) => {
    if (equal) { delete draft.value.columnProperties; return }
    try {
      const width = (draft.value.width ?? 794) - (draft.value.marginLeft ?? 72) - (draft.value.marginRight ?? 72)
      draft.value.columnProperties = documentSectionColumns(draft.value, width)
      draft.value.columnCount = draft.value.columnProperties.length
    } catch (reason) { error.value = reason instanceof Error ? reason.message : '分栏设置无效。' }
  },
})
type SectionNumberField = 'columnGap' | 'width' | 'height' | 'marginTop' | 'marginBottom' | 'marginLeft' | 'marginRight' | 'pageNumberStart'
function setSectionNumber(key: SectionNumberField, value: unknown) {
  // An empty input is not a request to clear an inherited or explicit setting.
  if (typeof value === 'number' && Number.isFinite(value)) draft.value[key] = value
}
function setColumnCount(value: number | string | null) {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 1 || value > 45) return
  if (draft.value.columnProperties) {
    const current = draft.value.columnProperties, available = Math.max(1, (draft.value.width ?? 794) - (draft.value.marginLeft ?? 72) - (draft.value.marginRight ?? 72))
    draft.value.columnProperties = Array.from({ length: value }, (_, index) => current[index] ?? { width: available / value, paddingEnd: index + 1 === value ? 0 : draft.value.columnGap ?? 18 })
  }
  draft.value.columnCount = value
}
function setColumnMeasure(index: number, key: 'width' | 'paddingEnd', value: number | string | null) {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < (key === 'width' ? Number.MIN_VALUE : 0)) return
  const column = draft.value.columnProperties?.[index]
  if (column) column[key] = value
}
watch(() => [props.open, props.sectionId] as const, ([open]) => { if (open) { draft.value = cloneModel(props.setup); error.value = '' } })
watch(() => props.setup, setup => { if (props.open) draft.value = cloneModel(setup) }, { deep: true })
watch(draft, value => {
  if (!props.open) return
  const patch = documentSectionSettingsDelta(props.setup, value)
  if (!Object.keys(patch).length) return
  try {
    validateDocumentSectionSetupPatch(value)
    error.value = ''
    emit('apply', props.sectionId, patch)
  } catch (reason) {
    error.value = reason instanceof Error ? reason.message : t('doc.section-settings.invalid', 'Invalid section settings')
  }
}, { deep: true })
</script>

<template>
  <Card v-if="open" class="section-settings-card" data-document-section-settings @keydown="onPanelKeydown" :title="t('doc.section-settings.title', 'Section settings')" size="small" variant="borderless">
    <template #extra><Button type="text" size="small" data-close-section-settings :aria-label="t('common.close', 'Close')" @click="emit('update:open', false)"><X :size="16" /></Button></template>
    <Form :model="draft" layout="horizontal" class="section-settings">
      <FormItem v-if="sectionOptions.length" :label="t('doc.section-settings.section', 'Section')">
        <Select :value="sectionId" :options="sectionOptions" @change="emit('selectSection', String($event))" />
      </FormItem>
      <FormItem name="columnCount" :label="t('doc.section-settings.column-count', 'Column count')">
        <InputNumber :value="draft.columnCount" :min="1" :max="45" :step="1" :precision="0" @update:value="setColumnCount" />
      </FormItem>
      <FormItem name="equalColumns" label="等宽分栏">
        <Switch v-model:checked="equalColumns" aria-label="等宽分栏" />
      </FormItem>
      <template v-if="draft.columnProperties">
        <template v-for="(column, index) in draft.columnProperties" :key="index">
          <FormItem :name="['columnProperties', index, 'width']" :label="`第 ${index + 1} 栏宽度 (px)`">
            <InputNumber :value="column.width" :min="0.001" :max="1000000" :aria-label="`第 ${index + 1} 栏宽度`" @update:value="value => setColumnMeasure(index, 'width', value)" />
          </FormItem>
          <FormItem v-if="index + 1 < draft.columnProperties.length" :name="['columnProperties', index, 'paddingEnd']" :label="`第 ${index + 1} 栏后间距 (px)`">
            <InputNumber :value="column.paddingEnd" :min="0" :max="1000000" :aria-label="`第 ${index + 1} 栏后间距`" @update:value="value => setColumnMeasure(index, 'paddingEnd', value)" />
          </FormItem>
        </template>
      </template>
      <FormItem v-else name="columnGap" :label="`${t('doc.section-settings.column-gap', 'Column gap')} (px)`">
        <InputNumber :value="draft.columnGap" @update:value="value => setSectionNumber('columnGap', value)" :min="0" :max="1000000" :step="1" :precision="1" :disabled="draft.columnCount === 1" />
      </FormItem>
      <FormItem name="columnSeparator" :label="t('doc.section-settings.separator', 'Separator')">
        <Select v-model:value="draft.columnSeparator" :options="separators" />
      </FormItem>
      <FormItem v-if="sectionId !== 'first'" name="sectionStart" :label="t('doc.section-settings.section-start', 'Section starts')">
        <Select v-model:value="sectionStartValue" :options="sectionStarts" />
      </FormItem>
      <div class="settings-heading">{{ t('doc.section-settings.page', 'Page size and margins') }}</div>
      <FormItem name="width" :label="`${t('doc.section-settings.width', 'Width')} (px)`">
        <InputNumber :value="draft.width" @update:value="value => setSectionNumber('width', value)" :min="1" :step="1" :precision="1" />
      </FormItem>
      <FormItem name="height" :label="`${t('doc.section-settings.height', 'Height')} (px)`">
        <InputNumber :value="draft.height" @update:value="value => setSectionNumber('height', value)" :min="1" :step="1" :precision="1" />
      </FormItem>
      <FormItem name="orientation" :label="t('doc.section-settings.orientation', 'Orientation')">
        <Select v-model:value="orientationValue" :options="orientations" />
      </FormItem>
      <FormItem name="marginTop" :label="`${t('doc.section-settings.margin-top', 'Top margin')} (px)`">
        <InputNumber :value="draft.marginTop" @update:value="value => setSectionNumber('marginTop', value)" :min="0" :step="1" :precision="1" />
      </FormItem>
      <FormItem name="marginBottom" :label="`${t('doc.section-settings.margin-bottom', 'Bottom margin')} (px)`">
        <InputNumber :value="draft.marginBottom" @update:value="value => setSectionNumber('marginBottom', value)" :min="0" :step="1" :precision="1" />
      </FormItem>
      <FormItem name="marginLeft" :label="`${t('doc.section-settings.margin-left', 'Left margin')} (px)`">
        <InputNumber :value="draft.marginLeft" @update:value="value => setSectionNumber('marginLeft', value)" :min="0" :step="1" :precision="1" />
      </FormItem>
      <FormItem name="marginRight" :label="`${t('doc.section-settings.margin-right', 'Right margin')} (px)`">
        <InputNumber :value="draft.marginRight" @update:value="value => setSectionNumber('marginRight', value)" :min="0" :step="1" :precision="1" />
      </FormItem>
      <FormItem name="pageNumberStart" :label="t('doc.section-settings.page-number-start', 'Page number starts at')">
        <InputNumber :value="draft.pageNumberStart" @update:value="value => setSectionNumber('pageNumberStart', value)" :min="1" :step="1" :precision="0" />
      </FormItem>
      <Alert v-if="error" class="settings-error" type="error" :title="error" show-icon role="alert" />
    </Form>
  </Card>
</template>

<style scoped>
.section-settings-card { height: 100%; min-height: 0; display: flex; flex-direction: column; }
.section-settings-card :deep(.ant-card-body) { min-height: 0; overflow: auto; }
.section-settings { display: grid; gap: 12px; }
.section-settings :deep(.ant-form-item) { margin-bottom: 0; }
.section-settings :deep(.ant-form-item-row) { display: grid; grid-template-columns: minmax(0, 1fr) minmax(140px, 160px); min-height: 32px; align-items: center; gap: 12px; }
.section-settings :deep(.ant-form-item-label) { text-align: start; }
.section-settings :deep(.ant-input-number), .section-settings :deep(.ant-select) { width: 100%; }
.settings-heading { padding-top: 8px; font-size: 13px; font-weight: 500; }
.settings-error { margin: 0; overflow-wrap: anywhere; }
</style>
