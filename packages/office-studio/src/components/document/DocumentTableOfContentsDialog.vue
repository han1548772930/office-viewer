<script setup lang="ts">
import { Alert, Checkbox, Form, FormItem, Modal, RadioGroup, Select, theme } from 'antdv-next'
import { computed, inject, ref, watch } from 'vue'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import type { DocumentTocOptions, DocumentTocUpdateMode } from '../../features/document/toc/document-toc.ts'
import type { DocumentTocActionState } from '../../features/document/toc/document-toc-command'

const props = defineProps<{
  open: boolean
  mode: 'insert' | 'update'
  options: DocumentTocOptions
  updateMode?: DocumentTocUpdateMode
  updateStates?: Partial<Record<DocumentTocUpdateMode, DocumentTocActionState>>
  disabled?: boolean
  error?: string
}>()

const emit = defineEmits<{
  'update:open': [open: boolean]
  apply: [payload: { options: DocumentTocOptions; updateMode?: DocumentTocUpdateMode }]
  closed: []
}>()

const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const draft = ref<DocumentTocOptions>({ ...props.options })
const draftUpdateMode = ref<DocumentTocUpdateMode>(props.updateMode ?? 'pageNumbersOnly')
const composing = ref(false)
const currentUpdateState = computed(() => props.mode === 'update' ? props.updateStates?.[draftUpdateMode.value] : undefined)
const { token } = theme.useToken()
const previewStyle = computed(() => ({ background: token.value.colorFillQuaternary, color: token.value.colorText,
  borderColor: token.value.colorBorderSecondary, '--toc-leader-color': token.value.colorTextTertiary }))
const previewIndent = computed(() => ({ fromTemplate: 18, classic: 14, modern: 20, simple: 12 })[draft.value.format])
function setShowPageNumbers(show: boolean) {
  draft.value.showPageNumbers = show
  if (!show) draft.value.rightAlignPageNumbers = false
}
const levelOptions = computed(() => Array.from({ length: 9 }, (_, index) => ({ value: index + 1, label: String(index + 1) })))
const formatOptions = computed(() => ([
  ['fromTemplate', 'document.toc.format-template'],
  ['classic', 'document.toc.format-classic'],
  ['modern', 'document.toc.format-modern'],
  ['simple', 'document.toc.format-simple'],
] as const).map(([value, key]) => ({ value, label: t(key, value) })))
const leaderOptions = computed(() => ([
  ['none', 'document.toc.leader-none'],
  ['dots', 'document.toc.leader-dots'],
  ['dashes', 'document.toc.leader-dashes'],
  ['underline', 'document.toc.leader-underline'],
] as const).map(([value, key]) => ({ value, label: t(key, value) })))
const updateOptions = computed(() => ([
  ['pageNumbersOnly', 'document.toc.update-pages'],
  ['all', 'document.toc.update-all'],
] as const).map(([value, key]) => ({ value, label: t(key, value), disabled: props.updateStates?.[value]?.available === false,
  title: props.updateStates?.[value]?.reason })))

watch(() => props.open, (open) => {
  composing.value = false
  if (!open) return
  draft.value = { ...props.options }
  draftUpdateMode.value = props.updateMode ?? 'pageNumbersOnly'
})

function apply() {
  if (!props.open || props.disabled || composing.value || currentUpdateState.value?.available === false) return
  emit('apply', {
    options: { ...draft.value },
    ...(props.mode === 'update' ? { updateMode: draftUpdateMode.value } : {}),
  })
}
</script>

<template>
  <Modal
    :open="open"
    :title="t(mode === 'insert' ? 'document.toc.custom' : 'document.toc.update', mode === 'insert' ? 'Custom table of contents' : 'Update Table of Contents')"
    :ok-text="t('common.apply', 'Apply')"
    :cancel-text="t('common.cancel', 'Cancel')"
    :width="mode === 'insert' ? 520 : 420"
    :ok-button-props="{ disabled: disabled || composing || currentUpdateState?.available === false }"
    :focus-trigger-after-close="false"
    :keyboard="!composing" :closable="{ afterClose: () => emit('closed'), disabled: composing }" :mask-closable="!composing" :cancel-button-props="{ disabled: composing }"
    destroy-on-hidden
    @ok="apply"
    @cancel="emit('update:open', false)"
  >
    <Form class="toc-dialog" layout="vertical" :model="draft" :disabled="disabled" @submit.prevent @compositionstart="composing = true" @compositionend="composing = false">
      <div v-if="mode === 'insert'" class="toc-grid">
        <FormItem :label="t('document.toc.levels', 'Show levels')">
          <Select v-model:value="draft.levels" :options="levelOptions" />
        </FormItem>
        <FormItem :label="t('document.toc.format', 'Format')">
          <Select v-model:value="draft.format" :options="formatOptions" />
        </FormItem>
      </div>
      <div v-if="mode === 'insert'" class="toc-options">
        <Checkbox :checked="draft.showPageNumbers" @update:checked="setShowPageNumbers">
          {{ t('document.toc.show-page-numbers', 'Show page numbers') }}
        </Checkbox>
        <Checkbox v-model:checked="draft.rightAlignPageNumbers" :disabled="!draft.showPageNumbers">
          {{ t('document.toc.right-align-page-numbers', 'Right align page numbers') }}
        </Checkbox>
        <FormItem class="toc-leader" :label="t('document.toc.tab-leader', 'Tab leader')">
          <Select v-model:value="draft.tabLeader" :options="leaderOptions" :disabled="!draft.showPageNumbers || !draft.rightAlignPageNumbers" />
        </FormItem>
      </div>
      <FormItem v-else class="toc-update-mode" :label="t('document.toc.update', 'Update Table of Contents')"
        :help="currentUpdateState?.reason" :validate-status="currentUpdateState?.available === false ? 'warning' : undefined">
        <RadioGroup role="radiogroup" v-model:value="draftUpdateMode" orientation="vertical" :options="updateOptions" :disabled="disabled" :aria-label="t('document.toc.update', 'Update Table of Contents')" />
      </FormItem>
      <section v-if="mode === 'insert'" class="toc-preview" :class="{ 'toc-preview-modern': draft.format === 'modern' }" :style="previewStyle" :aria-label="t('document.toc.preview', 'Preview')">
        <span class="toc-preview-title">{{ t('document.toc.preview', 'Preview') }}</span>
        <div v-for="level in Math.min(draft.levels, 3)" :key="level" class="toc-preview-row" :style="{ paddingInlineStart: `${(level - 1) * previewIndent}px` }">
          <span>{{ t('document.toc.preview-heading', 'Heading') }} {{ level }}</span>
          <span v-if="draft.showPageNumbers && draft.rightAlignPageNumbers" class="toc-preview-leader" aria-hidden="true">
            {{ draft.tabLeader === 'dots' ? '··········' : draft.tabLeader === 'dashes' ? '----------' : draft.tabLeader === 'underline' ? '__________' : '' }}
          </span>
          <span v-if="draft.showPageNumbers">{{ level }}</span>
        </div>
      </section>
      <Alert v-if="error" :title="error" type="error" show-icon />
    </Form>
  </Modal>
</template>

<style scoped>
.toc-dialog { display: grid; gap: 18px; padding-top: 8px; }
.toc-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 14px; }
.toc-dialog :deep(.ant-form-item) { min-width: 0; margin-bottom: 0; }
.toc-options { display: grid; gap: 10px; }
.toc-leader { display: grid; grid-template-columns: minmax(0, 1fr) 190px; align-items: center; column-gap: 12px; }
.toc-update-mode :deep(.ant-radio-group) { display: flex; flex-direction: column; gap: 12px; }
.toc-leader :deep(.ant-form-item-label), .toc-update-mode :deep(.ant-form-item-label) { padding: 0; }
.toc-leader :deep(.ant-form-item-control), .toc-update-mode :deep(.ant-form-item-control) { min-width: 0; }

.toc-preview { display: grid; gap: 4px; padding: 14px 16px; border: 1px solid; }
.toc-preview-modern { gap: 8px; }
.toc-preview-title { color: var(--toc-leader-color); font-size: 12px; }
.toc-preview-row { display: flex; min-width: 0; align-items: baseline; gap: 8px; }
.toc-preview-leader { flex: 1; overflow: hidden; color: var(--toc-leader-color); white-space: nowrap; }
@media (max-width: 520px) {
  .toc-grid { grid-template-columns: minmax(0, 1fr); }
  .toc-leader, .toc-update-mode { grid-template-columns: minmax(0, 1fr); }
}
</style>
