<script setup lang="ts">
import { computed, inject, onBeforeUnmount, watch } from 'vue'
import { Alert, Form, FormItem, Input, Modal } from 'antdv-next'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { useRibbonTheme } from '../../platform/ribbon/ribbon-theme.ts'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import { useSheetDialogDrag } from './use-sheet-dialog-drag.ts'
import { sheetSingleRangeLocales } from '../../i18n/sheets/locales/single-range.ts'

const props = defineProps<{ draft: string; locale: string; disabled: boolean; error?: string }>()
const emit = defineEmits<{ confirm: []; cancel: []; change: [value: string]; composition: [value: boolean] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const labels = computed(() => sheetSingleRangeLocales[props.locale] ?? sheetSingleRangeLocales['en-US']!)
let mounted = true
onBeforeUnmount(() => { mounted = false })
const style = useRibbonTheme(), input = useSheetMenuComposition()
const { composing } = input
watch(composing, value => { if (mounted) emit('composition', value) }, { flush: 'sync' })
const { renderDialog, startDrag } = useSheetDialogDrag(() => !props.disabled && !composing.value)
const blocked = computed(() => props.disabled || composing.value || !props.draft.trim() || !!props.error)
function confirm() { if (!blocked.value) emit('confirm') }
function cancel() { if (!composing.value) emit('cancel') }
function keydown(event: KeyboardEvent) {
  if (event.key !== 'Enter' && event.key !== 'Escape') return
  if (input.blocked(event)) { event.stopPropagation(); return }
  // Consume the helper's Escape before the document-level preview can see its parent.
  if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); cancel() }
}
</script>

<template>
  <Modal :open="true" :width="328" :mask="false" :scroll-lock="false" :keyboard="!composing" :style="style"
    :styles="{ wrapper: { pointerEvents: 'none' }, container: { pointerEvents: 'auto' } }"
    :focusable="{ trap: false, focusTriggerAfterClose: false }" :modal-render="renderDialog"
    :closable="{ disabled: composing }" :cancel-button-props="{ disabled: composing }" :ok-button-props="{ disabled: blocked }"
    :ok-text="t('sheets-formula-ui.rangeSelector.confirm', labels.confirm)" :cancel-text="t('sheets-formula-ui.rangeSelector.cancel', labels.cancel)"
    @cancel="cancel" @ok="confirm">
    <template #title><span class="single-range-title" @pointerdown="startDrag">{{ t('sheets-formula-ui.rangeSelector.title', labels.title) }}</span></template>
    <Form layout="vertical" @submit.prevent="confirm" @keydown.capture="keydown">
      <FormItem>
        <Input size="large" :auto-focus="true" :value="draft" :disabled="disabled" :aria-label="labels.title"
          :placeholder="t('sheets-formula-ui.rangeSelector.placeHolder', labels.placeHolder)"
          @update:value="value => emit('change', String(value ?? ''))" @compositionstart="input.start" @compositionend="input.end" />
      </FormItem>
      <Alert v-if="error" type="error" show-icon :title="error" />
    </Form>
  </Modal>
</template>

<style scoped>
.single-range-title { display: block; cursor: move; touch-action: none; user-select: none; }
</style>
