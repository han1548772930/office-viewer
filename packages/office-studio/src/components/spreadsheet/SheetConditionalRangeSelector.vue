<script setup lang="ts">
import { computed, inject, ref, watch } from 'vue'
import { Alert, Button, Form, Input, Modal } from 'antdv-next'
import { Plus, X } from 'lucide-vue-next'
import type { CellRange } from '../../domain/model.ts'
import type { SheetFormulaReferenceGuide } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { useRibbonTheme } from '../../platform/ribbon/ribbon-theme.ts'
import { useSheetDialogDrag } from './use-sheet-dialog-drag.ts'

const props = defineProps<{
  open: boolean; draft: string; disabled?: boolean
  formatRange(range: CellRange): string; parseRanges(text: string): CellRange[]
}>()
const emit = defineEmits<{ confirm: [draft: string]; cancel: []; closed: [] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const themeStyle = useRibbonTheme()
const composing = ref(false), entries = ref<string[]>([]), activeRow = ref(0), error = ref(false)
const { renderDialog, startDrag, resetDrag } = useSheetDialogDrag(() => props.open && !props.disabled && !composing.value)
const title = computed(() => t('sheets-formula-ui.rangeSelector.title', '选择范围'))
const confirmDisabled = computed(() => props.disabled || composing.value || !entries.value.some(entry => entry.trim()))
const guides = computed<SheetFormulaReferenceGuide[]>(() => entries.value.flatMap((text, index) => {
  try {
    return props.parseRanges(text).map(range => ({ source: index, range: {
      startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol,
    } }))
  } catch { return [] }
}))

watch(() => props.open, open => {
  composing.value = false
  if (!open) return
  resetDrag()
  entries.value = props.draft.split(/[;,]/).map(text => text.trim()).filter(Boolean)
  if (!entries.value.length) entries.value = ['']
  activeRow.value = entries.value.length - 1
  error.value = false
}, { immediate: true })
function pickRange(range: CellRange, append: boolean): void {
  if (!props.open || props.disabled || composing.value) return
  const address = props.formatRange(range)
  if (entries.value.some(text => text.trim().toUpperCase() === address)) return
  const active = activeRow.value
  if (append && entries.value[active]?.trim()) activeRow.value = entries.value.push(address) - 1
  else entries.value.splice(active, 1, address)
  error.value = false
}

function addRange(): void { activeRow.value = entries.value.push('') - 1; error.value = false }
function removeRange(index: number): void {
  entries.value.splice(index, 1)
  activeRow.value = Math.min(index < activeRow.value ? activeRow.value - 1 : activeRow.value, entries.value.length - 1)
  error.value = false
}
function confirm(): void {
  if (confirmDisabled.value) return
  try {
    emit('confirm', props.parseRanges(entries.value.join(';')).map(props.formatRange).join(';'))
  } catch {
    error.value = true
  }
}
function cancel(): void { if (!composing.value) emit('cancel') }
function guardComposition(event: KeyboardEvent): void {
  if ((composing.value || event.isComposing || event.keyCode === 229) && ['Enter', 'Escape'].includes(event.key)) event.stopPropagation()
}
defineExpose({ composing, guides, activeRow, pickRange })
</script>

<template>
  <Modal :open="open" :width="328" :mask="false" :scroll-lock="false" :keyboard="!composing"
    :style="themeStyle" :styles="{ wrapper: { pointerEvents: 'none' }, container: { pointerEvents: 'auto' } }"
    :focusable="{ trap: false, focusTriggerAfterClose: false }" :modal-render="renderDialog"
    :closable="{ disabled: composing, afterClose: () => emit('closed') }" :ok-button-props="{ disabled: confirmDisabled }"
    :cancel-button-props="{ disabled: composing }" :ok-text="t('common.confirm', '确认')" :cancel-text="t('common.cancel', '取消')"
    @ok="confirm" @cancel="cancel">
    <template #title><span class="conditional-range-title" @pointerdown="startDrag">{{ title }}</span></template>
    <Form layout="vertical" @submit.prevent="confirm" @compositionstart.capture="composing = true" @compositionend.capture="composing = false" @keydown.capture="guardComposition">
      <div class="conditional-picker-rows">
        <div v-for="(_, index) in entries" :key="index" class="conditional-picker-row">
          <Input v-model:value="entries[index]" :disabled="disabled" :auto-focus="index === activeRow"
            :aria-label="title + ' ' + (index + 1)" :placeholder="t('sheets-formula-ui.rangeSelector.placeHolder', 'A1:B4')"
            @focus="activeRow = index" @update:value="error = false" />
          <Button v-if="entries.length > 1" type="text" size="small" :disabled="disabled || composing"
            :aria-label="t('common.remove', '移除') + ' ' + (index + 1)" @click="removeRange(index)"><X :size="14" /></Button>
        </div>
      </div>
      <Button type="link" :disabled="disabled || composing" @click="addRange"><Plus :size="14" />{{ t('sheets-formula-ui.rangeSelector.addAnotherRange', '添加其他范围') }}</Button>
      <Alert v-if="error" type="error" :title="t('conditional.error.range', '范围格式无效。')" show-icon />
    </Form>
  </Modal>
</template>

<style scoped>
.conditional-range-title { display: block; cursor: move; touch-action: none; user-select: none; }
.conditional-picker-rows { display: grid; gap: 8px; max-height: 240px; overflow: auto; padding: 2px; }
.conditional-picker-row { display: flex; min-width: 0; align-items: center; gap: 8px; }
</style>
