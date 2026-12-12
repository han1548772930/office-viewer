<script setup lang="ts">
import { computed, inject, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal } from 'antdv-next'
import { sheetSingleRangeLocales } from '../../i18n/sheets/locales/single-range.ts'
import { Grid2X2 } from 'lucide-vue-next'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { useRibbonTheme } from '../../platform/ribbon/ribbon-theme.ts'
import { sheetTableControlHost } from './use-sheet-table-workbench.ts'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import { useSheetDialogDrag } from './use-sheet-dialog-drag.ts'

const props = defineProps<{ open: boolean; locale: string; auxiliary: boolean; draft: string; validation: string; error: string; canSubmit: boolean; picking: boolean; submit(range: string): boolean }>()
const emit = defineEmits<{ cancel: []; closed: []; 'update:draft': [value: string]; 'begin-pick': []; 'stop-pick': []; auxiliary: [] }>()
const host = inject(sheetTableControlHost, undefined)
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const style = useRibbonTheme(), input = useSheetMenuComposition()
const { composing } = input
const { renderDialog, startDrag, resetDrag } = useSheetDialogDrag(() => props.open && props.canSubmit && !composing.value)
watch(() => props.open, () => { input.reset(); resetDrag() }, { immediate: true })
watch(composing, active => { if (!active) beginPick() })
const disabled = computed(() => !props.open || props.auxiliary || !props.canSubmit || composing.value || !props.draft.trim())
function confirm(): void { if (!disabled.value) props.submit(props.draft.trim()) }
function cancel(): void { if (!props.auxiliary && !composing.value) emit('cancel') }
function beginPick(): void { if (props.open && !props.auxiliary && props.canSubmit && !composing.value) emit('begin-pick') }
function togglePick(): void { if (props.canSubmit && !composing.value) emit('auxiliary') }
function startComposition(): void { input.start(); emit('stop-pick') }
function keydown(event: KeyboardEvent) {
  if ((event.key === 'Enter' || event.key === 'Escape') && input.blocked(event)) event.stopPropagation()
}
</script>

<template>
  <Modal :closable="{ disabled: composing || auxiliary, afterClose: () => emit('closed') }" :open="open" :width="300" :footer="null"
    :keyboard="!composing && !auxiliary" :style="style" :mask="false" :scroll-lock="false"
    :styles="{ wrapper: { pointerEvents: 'none' }, container: { pointerEvents: 'auto' } }"
    :focusable="{ trap: false, focusTriggerAfterClose: false }" :modal-render="renderDialog" @cancel="cancel">
    <template #title><span class="sheet-table-selector-title" @pointerdown="startDrag">{{ host?.resizing() ? t('sheet.table.selectRange', '选择表格范围') : t('sheet.table.create', '创建表格') }}</span></template>
    <Form layout="vertical" class="sheet-table-selector" @keydown.capture="keydown" @submit.prevent="confirm">
      <FormItem :label="t('sheet.table.range', '表格范围')" name="range">
        <Input :value="draft" :auto-focus="true" :disabled="!canSubmit || auxiliary" :aria-label="t('sheet.table.range', '表格范围')"
          @update:value="value => emit('update:draft', value)" @focus="beginPick" @compositionstart="startComposition" @compositionend="input.end">
          <template #suffix>
            <Button type="text" size="small" :disabled="!canSubmit || composing || auxiliary" :aria-pressed="picking"
              :aria-label="t('sheets-formula-ui.rangeSelector.buttonTooltip', (sheetSingleRangeLocales[locale] ?? sheetSingleRangeLocales['en-US']!).buttonTooltip)" @pointerdown.prevent @click="togglePick"><Grid2X2 :size="16" /></Button>
          </template>
        </Input>
      </FormItem>
      <Alert v-if="error || validation" type="error" show-icon :title="error || validation" />
      <div class="sheet-table-selector-actions">
        <Button :disabled="composing || auxiliary" @click="cancel">{{ t('sheet.table.cancel', '取消') }}</Button>
        <Button type="primary" html-type="submit" :disabled="disabled">{{ t('sheet.table.confirm', '确认') }}</Button>
      </div>
    </Form>
  </Modal>
</template>

<style scoped>
.sheet-table-selector-title { display: block; cursor: move; touch-action: none; user-select: none; }
.sheet-table-selector-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px; }
</style>
