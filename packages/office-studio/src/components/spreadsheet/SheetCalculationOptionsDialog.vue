<script setup lang="ts">
import { computed, reactive, ref, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, InputNumber, Modal } from 'antdv-next'
import { MAX_ITERATION_COUNT, type IWorkbookCalculationSettings } from '../../domain/workbook-calculation.ts'
import { formulaCalculationDraft, validateFormulaCalculationDraft } from '../../features/formula/formula-calculation-options.ts'

const props = defineProps<{ settings: IWorkbookCalculationSettings | undefined; editable: boolean; error: string }>()
const emit = defineEmits<{ cancel: []; closed: []; confirm: [settings: IWorkbookCalculationSettings] }>()
const submitted = ref(false)
const composing = ref(false)
const draft = reactive({ enabled: false, count: '', change: '' })
const numbers = reactive<{ count: string | null; change: string | null }>({ count: null, change: null })
watch(() => props.settings, (settings) => {
  submitted.value = false
  composing.value = false
  if (!settings) return
  Object.assign(draft, formulaCalculationDraft(settings))
  numbers.count = draft.count
  numbers.change = draft.change
}, { immediate: true })

const validation = computed(() => props.settings ? validateFormulaCalculationDraft(draft, props.settings) : undefined)
const countError = computed(() => submitted.value && validation.value?.invalidCount ? `请输入 1 到 ${MAX_ITERATION_COUNT} 的整数。` : undefined)
const changeError = computed(() => submitted.value && validation.value?.invalidChange ? '请输入大于 0 的有限数值。' : undefined)
function confirm(event?: KeyboardEvent): void {
  if (composing.value || event?.isComposing || !props.editable || !props.settings) return
  event?.preventDefault()
  submitted.value = true
  if (validation.value?.settings) emit('confirm', validation.value.settings)
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="Boolean(settings)" title="计算选项" :width="420" :mask="{ closable: false }" :keyboard="!composing"
    ok-text="确定" cancel-text="取消" :ok-button-props="{ disabled: !editable || composing }" :focus-trigger-after-close="false"
    @ok="confirm()" @cancel="() => { if (!composing) emit('cancel') }" >
    <Form :model="draft" layout="vertical" :disabled="!editable" @submit.prevent="confirm()">
      <p>这些设置应用于当前工作簿。</p>
      <FormItem>
        <Checkbox v-model:checked="draft.enabled">启用迭代计算</Checkbox>
      </FormItem>
      <FormItem name="count" :label="`最大迭代次数（1–${MAX_ITERATION_COUNT}）`" :help="countError" :validate-status="countError ? 'error' : undefined">
        <InputNumber v-model:value="numbers.count" string-mode :change-on-blur="false" :controls="false" :keyboard="false" inputmode="numeric"
          :disabled="!editable || !draft.enabled" aria-label="最大迭代次数" class="calculation-number" @input="draft.count = $event"
          @press-enter="confirm" @compositionstart="composing = true" @compositionend="composing = false" />
      </FormItem>
      <FormItem name="change" label="最大误差" :help="changeError" :validate-status="changeError ? 'error' : undefined">
        <InputNumber v-model:value="numbers.change" string-mode :change-on-blur="false" :controls="false" :keyboard="false" inputmode="decimal"
          :disabled="!editable || !draft.enabled" aria-label="最大误差" class="calculation-number" @input="draft.change = $event"
          @press-enter="confirm" @compositionstart="composing = true" @compositionend="composing = false" />
      </FormItem>
      <Alert v-if="error" type="error" :message="error" show-icon />
    </Form>
  </Modal>
</template>

<style scoped>
.calculation-number { width: 100%; }
</style>
