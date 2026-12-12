<script setup lang="ts">
import { computed, inject, ref, useId } from 'vue'
import { Button, Form, FormItem, InputNumber, Select } from 'antdv-next'
import type { DocumentListNestingMenuState } from '../../features/document/commands/document-commands'
import { listMarker, listPickerPresets, type ListKind, type ListPreset } from '../../features/document/model/document-lists'
import { OfficeTranslatorKey } from '../../i18n/office-i18n'
import { useRibbonTheme } from '../../platform/ribbon/ribbon-theme'

const props = defineProps<{ kind: ListKind; active?: ListPreset; title: string; canRestart?: boolean; canContinue?: boolean; disabled?: boolean;
  listNesting?: DocumentListNestingMenuState }>()
const emit = defineEmits<{ insert: [value: ListPreset]; execute: [commandId: string, params?: Record<string, unknown>] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const themeStyle = useRibbonTheme()
const levelInputId = useId()
const numbering = ref<{ start: number | null }>({ start: 1 })
const composing = ref(false)
const levelLabel = computed(() => t('doc.list.change-level', '更改列表级别'))
const levelOptions = computed(() => (props.listNesting?.options ?? []).map(option => ({ ...option,
  label: option.preview ? `${option.value + 1} · ${option.preview}` : String(option.value + 1),
})))
function chooseLevel(value: unknown) {
  if (props.disabled || !props.listNesting?.options.some(option => option.value === value && !option.disabled)) return
  emit('execute', 'doc.command.set-list-nesting-level', { level: value })
}
function popupContainer(trigger: HTMLElement) { return trigger.parentElement ?? trigger }
function restart() {
  if (props.disabled) return
  const start = numbering.value.start
  if (!composing.value && props.canRestart && typeof start === 'number' && Number.isSafeInteger(start) && start >= 1 && start <= 2147483647) emit('execute', 'doc.command.restart-list-numbering', { start })
}
function onNumberingKeydown(event: KeyboardEvent) {
  if ((event.key === 'Enter' || event.key === 'Escape') && (composing.value || event.isComposing || event.keyCode === 229)) {
    event.preventDefault()
    event.stopPropagation()
  }
}
const cards = computed(() => listPickerPresets[props.kind].map(preset => ({
  preset, preview: [0, 1, 2, 0].map(level => ({ level, glyph: listMarker(preset, level) })),
})))
</script>

<template>
  <div class="doc-list-picker" :style="themeStyle" role="group" :aria-label="title" @keydown.capture="onNumberingKeydown">
    <Button v-for="card in cards" :key="card.preset" class="doc-list-card" :disabled="disabled" :aria-pressed="active === card.preset"
      :aria-label="`${title}: ${card.preview.slice(0, 3).map(row => row.glyph).join(' ')}`" :data-list-preset="card.preset" @mousedown.prevent @click="emit('insert', card.preset)">
      <span class="doc-list-preview" aria-hidden="true">
        <span v-for="(row, index) in card.preview" :key="index" class="doc-list-row" :style="{ paddingInlineStart: `${row.level * 8}px` }">
          <span>{{ row.glyph }}</span><i />
        </span>
      </span>
    </Button>
    <div class="doc-numbering-actions">
      <Form :disabled="disabled" layout="vertical">
        <FormItem :label="levelLabel" :html-for="levelInputId">
          <Select :id="levelInputId" :value="listNesting?.level" :placeholder="levelLabel" :options="levelOptions"
            :disabled="disabled || !levelOptions.some(option => !option.disabled)" :get-popup-container="popupContainer" @update:value="chooseLevel" />
        </FormItem>
      </Form>
      <Form v-if="kind === 'numbered'" class="doc-numbering-restart" :model="numbering" :disabled="disabled" layout="vertical" @finish="restart">
        <FormItem label="起始编号" name="start" :rules="[{ required: true, type: 'integer', min: 1, max: 2147483647 }]">
          <InputNumber v-model:value="numbering.start" :min="1" :max="2147483647" :precision="0" :disabled="disabled || !canRestart" aria-label="起始编号"
            @compositionstart="composing = true" @compositionend="composing = false" />
        </FormItem>
        <Button html-type="submit" :disabled="disabled || !canRestart || composing">重新编号</Button>
        <Button :disabled="disabled || !canContinue" @mousedown.prevent @click="emit('execute', 'doc.command.continue-list-numbering')">继续前一编号</Button>
      </Form>
    </div>
  </div>
</template>

<style scoped>
.doc-list-picker { display: grid; grid-template-columns: repeat(3, minmax(0, 72px)); gap: 8px; padding: 6px; }
.doc-list-card { width: 100%; height: 80px; padding: 0; overflow: hidden; border-radius: 4px; background: var(--ribbon-surface); color: var(--ribbon-text); }
.doc-list-card[aria-pressed="true"]:not(:disabled), .doc-list-card:not(:disabled):hover { border-color: var(--ribbon-primary); }
.doc-list-card:disabled { color: var(--ribbon-disabled); }
.doc-list-preview { box-sizing: border-box; width: 100%; height: 100%; padding: 8px; display: grid; grid-template-rows: repeat(4, 1fr); gap: 4px; }
.doc-list-row { display: flex; align-items: center; gap: 4px; min-width: 0; font-size: 10px; line-height: 1; }
.doc-list-row > span {
  width: 12px;
  flex: 0 0 12px;
  overflow: hidden;
  text-align: center;
}
.doc-list-row i { min-width: 2px; flex: 1; height: 4px; border-radius: 2px; background: var(--ribbon-border); }
.doc-numbering-actions { grid-column: 1 / -1; display: flex; flex-direction: column; gap: 6px; padding-block-start: 6px; border-block-start: 1px solid var(--ribbon-border); }
.doc-numbering-restart { display: flex; flex-direction: column; gap: 6px; }
.doc-numbering-actions :deep(.ant-form-item) { margin-block-end: 0; }
.doc-numbering-actions :deep(.ant-input-number) { width: 100%; }
</style>
