<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, reactive, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal, Select, Spin, Tabs, Tooltip, theme } from 'antdv-next'
import type { FormInstance } from 'antdv-next'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import { Link2 } from 'lucide-vue-next'
import { buildSheetFunctionFormula, SHEET_COMMON_FUNCTION_CATALOG, SHEET_FUNCTION_CATALOG } from '../../features/sheet-workbench/sheet-function-catalog.ts'
import { joinSheetFunctionArguments, sheetFunctionArgumentLayout, sheetFunctionArgumentSlots, sheetFunctionArgumentValues,
  sheetFunctionGroupsForArguments, splitSheetFunctionArguments } from '../../features/sheet-workbench/sheet-function-arguments.ts'
import { sheetFunctionPreviewText, type SheetFunctionPreviewRequest, type SheetFunctionPreviewState } from '../../features/sheet-workbench/sheet-function-preview.ts'
import { sheetFunctionReferenceSlot, type SheetFunctionReferenceRequest, type SheetFunctionReferenceResult } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import type { SheetExternalFormulaLocation } from '../../features/sheet-workbench/sheet-formula-external-reference.ts'

const props = defineProps<{ open: boolean; name: string; category: string | null; argumentsText: string; disabled?: boolean; error?: string
  referenceResult?: SheetFunctionReferenceResult; showExternalReference?: boolean; externalReferenceAvailable?: boolean; referenceSuspended?: boolean
  externalReferences?: readonly SheetExternalFormulaLocation[]; previewState?: SheetFunctionPreviewState }>()
const emit = defineEmits<{
  (event: 'update:open', value: boolean): void
  (event: 'update:name', value: string): void
  (event: 'update:category', value: string | null): void
  (event: 'update:argumentsText', value: string): void
  (event: 'confirm'): void
  (event: 'reference-request', request?: SheetFunctionReferenceRequest): void
  (event: 'reference-finish', id: number, accepted: boolean): void
  (event: 'pick-external-reference'): void
  (event: 'preview-request', request?: SheetFunctionPreviewRequest): void
}>()
const { token } = theme.useToken(), TextArea = Input.TextArea
const form = ref<FormInstance>(), mode = ref('fields'), groupCount = ref(0), localError = ref('')
const mainIme = useSheetMenuComposition(), referenceIme = useSheetMenuComposition()
const mainComposing = mainIme.composing, referenceComposing = referenceIme.composing
const validating = ref(false)
let confirmation = 0
function invalidateConfirmation() {
  ++confirmation
  validating.value = false
}
const draft = reactive<{ values: Record<string, string>; text: string }>({ values: {}, text: '' })
const referenceTarget = ref<{ id: number; slotId?: string; label: string }>()
const referenceValue = ref(''), referenceRoot = ref<HTMLElement>()
let publishedSelection = { start: 0, end: 0 }
let referenceSequence = 0
function referenceSelection(): { start: number; end: number } {
  const input = referenceRoot.value?.querySelector('input')
  return input ? { start: input.selectionStart ?? referenceValue.value.length, end: input.selectionEnd ?? referenceValue.value.length }
    : { start: referenceValue.value.length, end: referenceValue.value.length }
}
function publishReference(selection = referenceSelection()): void {
  if (!referenceTarget.value || !props.open) return
  publishedSelection = selection
  emit('reference-request', { id: referenceTarget.value.id, text: referenceValue.value, ...selection, composing: referenceComposing.value })
}
function beginReference(slotId?: string, label = '参数表达式'): void {
  if (!props.open || props.disabled || mainComposing.value || referenceComposing.value || referenceTarget.value || props.referenceSuspended) return
  referenceTarget.value = { id: ++referenceSequence, slotId, label }
  referenceValue.value = slotId === undefined ? draft.text : draft.values[slotId] ?? ''
  const selection = { start: 0, end: referenceValue.value.length }
  if (!sheetFunctionReferenceSlot({ id: referenceSequence, text: referenceValue.value, ...selection, composing: false })) selection.start = selection.end
  publishReference(selection)
  const id = referenceSequence
  void nextTick(() => { if (referenceTarget.value?.id === id) focusReference(selection) })
}
function focusReference(selection = referenceSelection()): void {
  if (!props.open || !referenceTarget.value || referenceComposing.value || props.referenceSuspended) return
  const input = referenceRoot.value?.querySelector('input')
  input?.focus(); input?.setSelectionRange(selection.start, selection.end)
}
function captureReference(event: Event): void {
  const input = event.target
  if (!(input instanceof HTMLInputElement) || !referenceRoot.value?.contains(input)) return
  referenceValue.value = input.value
  publishReference({ start: input.selectionStart ?? input.value.length, end: input.selectionEnd ?? input.value.length })
}
function referenceComposition(event: CompositionEvent, composing: boolean): void {
  if (composing) referenceIme.start()
  else referenceIme.end()
  captureReference(event)
}
watch(referenceComposing, active => {
  if (!active && referenceTarget.value && !props.referenceSuspended) publishReference()
})
function finishReference(accept: boolean, event?: KeyboardEvent): void {
  const target = referenceTarget.value
  if (!props.open || !target || referenceIme.blocked(event) || props.referenceSuspended || accept && props.disabled) return
  if (accept && !props.disabled) {
    if (target.slotId === undefined) draft.text = referenceValue.value
    else draft.values[target.slotId] = referenceValue.value
  }
  emit('reference-finish', target.id, accept && !props.disabled)
  referenceTarget.value = undefined; emit('reference-request')
  void nextTick(() => { if (props.open && referenceSequence === target.id && !referenceTarget.value) form.value?.focusField(target.slotId === undefined ? 'text' : ['values', target.slotId]) })
}
function referenceKeydown(event: KeyboardEvent): void {
  if (event.key !== 'Escape' || event.isComposing || event.keyCode === 229 || referenceComposing.value) return
  event.preventDefault(); event.stopPropagation(); finishReference(false)
}
function changeMainOpen(open: boolean): void {
  // The main modal can still emit a closing-mask click during its exit
  // transition. The range picker already owns that gesture and its draft.
  if (referenceTarget.value || mainComposing.value) return
  if (!open) invalidateConfirmation()
  emit('update:open', open)
}
watch(() => props.referenceResult, result => {
  if (!result || result.id !== referenceTarget.value?.id || !props.open || props.disabled || referenceComposing.value) return
  referenceValue.value = result.text
  publishReference({ start: result.caret, end: result.caret })
  void nextTick(() => { if (props.referenceResult === result) focusReference({ start: result.caret, end: result.caret }) })
})
function afterReferenceOpen(open: boolean): void {
  if (open) focusReference(publishedSelection)
}
watch(() => [props.open, props.name] as const, () => {
  ++referenceSequence
  referenceTarget.value = undefined; mainIme.reset(); referenceIme.reset(); emit('reference-request')
})
const entry = computed(() => SHEET_FUNCTION_CATALOG.find(value => value.name === props.name))
const layout = computed(() => entry.value ? sheetFunctionArgumentLayout(entry.value) : undefined)
const minimumGroups = computed(() => layout.value?.repeat.some(parameter => parameter.required) ? 1 : 0)
const effectiveGroupCount = computed(() => Math.max(minimumGroups.value, Math.min(groupCount.value, layout.value?.maximumGroups ?? 0)))
const slots = computed(() => entry.value ? sheetFunctionArgumentSlots(entry.value, effectiveGroupCount.value) : [])
const entries = computed(() => props.category === '常用与统计' ? SHEET_COMMON_FUNCTION_CATALOG
  : SHEET_FUNCTION_CATALOG.filter(value => props.category === null || value.category === props.category))
const nameOptions = computed(() => entries.value.map(value => ({ value: value.name, label: `${value.name} · ${value.label}` })))
function sortFunctionOptions(left: { value?: unknown }, right: { value?: unknown }, { searchValue }: { searchValue: string }): number {
  const query = searchValue.trim().toUpperCase()
  if (!query) return 0
  const rank = (option: { value?: unknown }) => {
    const name = String(option.value ?? '').toUpperCase()
    return name === query ? 0 : name.startsWith(query) ? 1 : 2
  }
  return rank(left) - rank(right)
}
const categoryOptions = [{ value: '', label: '全部' }, { value: '常用与统计', label: '常用函数' },
  ...['财务', '日期与时间', '数学', '统计', '查找与引用', '数据库', '文本', '逻辑', '信息', '工程', '兼容', 'Web', '数组', '运算符']
    .filter(category => SHEET_FUNCTION_CATALOG.some(value => value.category === category)).map(value => ({ value, label: value }))]
const selectedCategory = computed({ get: () => props.category ?? '', set: value => {
  if (mainComposing.value) return
  emit('update:category', value || null)
  const options = value === '常用与统计' ? SHEET_COMMON_FUNCTION_CATALOG : SHEET_FUNCTION_CATALOG.filter(candidate => !value || candidate.category === value)
  if (!options.some(candidate => candidate.name === props.name) && options[0]) emit('update:name', options[0].name)
} })
const selectedName = computed({ get: () => props.name, set: value => { if (!mainComposing.value) emit('update:name', value) } })
const formModel = computed(() => ({ ...draft, name: selectedName.value, category: selectedCategory.value }))
const preview = computed(() => {
  if (!entry.value) return ''
  try {
    const text = mode.value === 'text' ? draft.text : joinSheetFunctionArguments(entry.value, slots.value, draft.values, props.externalReferences)
    return buildSheetFunctionFormula(entry.value.name, text, props.externalReferences)
  }
  catch { return `=${entry.value.name}(…)` }
})
const calculationRequest = computed<SheetFunctionPreviewRequest | undefined>(() => {
  const selected = entry.value
  if (!props.open || props.disabled || !selected || mainComposing.value || referenceComposing.value
    || referenceTarget.value || props.referenceSuspended) return undefined
  let args: SheetFunctionPreviewRequest['arguments'] = [], functionFormula: string | undefined
  if (mode.value === 'fields') {
    args = sheetFunctionArgumentValues(slots.value, draft.values)
    try { functionFormula = buildSheetFunctionFormula(selected.name,
      joinSheetFunctionArguments(selected, slots.value, draft.values, props.externalReferences), props.externalReferences) } catch { /* Partial fields still preview their own expressions. */ }
  } else {
    try { args = splitSheetFunctionArguments(draft.text, props.externalReferences).map((text, index) => ({ id: `text:${index}`, text })) } catch { /* An unfinished text expression has no reliable argument boundaries. */ }
    try { functionFormula = buildSheetFunctionFormula(selected.name, draft.text.trim(), props.externalReferences) } catch { /* Keep an incomplete formula out of the owner evaluation. */ }
  }
  return { name: selected.name, arguments: args, ...(functionFormula ? { functionFormula, formula: functionFormula } : {}) }
})
const calculationState = computed(() => props.previewState?.request === calculationRequest.value ? props.previewState : undefined)
function argumentResult(id: string): string {
  if (!calculationRequest.value?.arguments.some(argument => argument.id === id && argument.text.trim())) return '—'
  return sheetFunctionPreviewText(calculationState.value?.status === 'ready' ? calculationState.value.result?.arguments[id] : undefined)
}
const stopPreview = watch(calculationRequest, request => emit('preview-request', request), { immediate: true, flush: 'sync' })
// Form validation can resolve after a different argument group, function or
// picker has taken over. Invalidate even if the previous values are restored.
watch([() => props.open, () => props.disabled, () => props.name, () => props.category,
  () => props.referenceSuspended, () => props.externalReferences, mode, groupCount, referenceTarget, mainComposing, draft],
  invalidateConfirmation, { flush: 'sync' })
onBeforeUnmount(() => { invalidateConfirmation(); stopPreview(); emit('preview-request'); emit('reference-request') })
function hydrate(text: string): void {
  draft.text = text; draft.values = {}; localError.value = ''
  if (!entry.value) return
  try {
    const values = splitSheetFunctionArguments(text, props.externalReferences)
    groupCount.value = sheetFunctionGroupsForArguments(entry.value, values.length)
    for (let index = 0; index < slots.value.length; index++) draft.values[slots.value[index]!.id] = values[index] ?? ''
  } catch (error) { mode.value = 'text'; localError.value = error instanceof Error ? error.message : '参数语法无效。' }
}
watch(() => [props.open, props.name] as const, () => { if (props.open) { mode.value = 'fields'; hydrate(props.argumentsText) } }, { immediate: true })
function changeMode(value: string | number): void {
  if (mainComposing.value) return
  if (value === 'text' && entry.value) {
    try { draft.text = joinSheetFunctionArguments(entry.value, slots.value, draft.values, props.externalReferences) }
    catch { draft.text = slots.value.map(slot => draft.values[slot.id] ?? '').join(',').replace(/,+$/, '') }
  } else if (value === 'fields') { mode.value = 'fields'; hydrate(draft.text); return }
  mode.value = String(value)
}
function changeGroups(delta: number): void {
  const next = effectiveGroupCount.value + delta
  if (!layout.value || next < minimumGroups.value || next > layout.value.maximumGroups || props.disabled || mainComposing.value) return
  groupCount.value = next; localError.value = ''
  const remaining = new Set(slots.value.map(slot => slot.id))
  for (const id of Object.keys(draft.values)) if (!remaining.has(id)) delete draft.values[id]
  for (const slot of slots.value) if (draft.values[slot.id] === undefined) draft.values[slot.id] = ''
}
function useExample(): void { if (entry.value && !props.disabled && !mainComposing.value) hydrate(entry.value.example) }
async function confirm(event?: Event): Promise<void> {
  const selected = entry.value
  if (validating.value || !props.open || props.disabled || !selected || mainComposing.value || referenceTarget.value || props.referenceSuspended
    || event && 'isComposing' in event && (event.isComposing || 'keyCode' in event && event.keyCode === 229)) return
  localError.value = ''
  const version = ++confirmation
  validating.value = true
  try {
    if (mode.value === 'fields') {
      if (!form.value) return
      await form.value.validateFields()
    }
    if (version !== confirmation) return
    if (!props.open || props.disabled || mainComposing.value || entry.value !== selected || referenceTarget.value || props.referenceSuspended) return
    const text = mode.value === 'text' ? draft.text.trim() : joinSheetFunctionArguments(selected, slots.value, draft.values, props.externalReferences)
    buildSheetFunctionFormula(selected.name, text, props.externalReferences)
    emit('update:argumentsText', text); emit('confirm')
  } catch (error) {
    if (version === confirmation && error instanceof Error) localError.value = error.message
  } finally {
    if (version === confirmation) validating.value = false
  }
}
</script>

<template>
  <Modal :open="open && !referenceTarget" :mask="!referenceTarget" title="插入函数" :width="760" ok-text="插入到公式栏" cancel-text="取消"
    :keyboard="!mainComposing" :ok-button-props="{ disabled: disabled || mainComposing || validating }" :cancel-button-props="{ disabled: mainComposing }"
    :focusable="{ trap: !referenceTarget, focusTriggerAfterClose: false }"
    :styles="referenceTarget ? { wrapper: { pointerEvents: 'none' }, container: { pointerEvents: 'none' } } : undefined"
    @update:open="changeMainOpen" @ok="confirm">
    <Form ref="form" :model="formModel" layout="vertical" :disabled="disabled" class="function-form" @submit.prevent
      @compositionstart.capture="mainIme.start" @compositionend.capture="mainIme.end">
      <div class="function-selectors">
        <FormItem name="category" label="函数类别"><Select v-model:value="selectedCategory" :options="categoryOptions" aria-label="函数类别" /></FormItem>
        <FormItem name="name" label="函数名称"><Select v-model:value="selectedName" :options="nameOptions" aria-label="函数名称" :show-search="{ optionFilterProp: 'label', filterSort: sortFunctionOptions }" /></FormItem>
      </div>
      <p v-if="entry" class="function-description" :style="{ color: token.colorTextSecondary }">{{ entry.description }}</p>
      <Tabs :active-key="mode" :items="[{ key: 'fields', label: '函数参数' }, { key: 'text', label: '参数表达式' }]" @change="changeMode" />
      <div v-if="mode === 'fields'" class="function-parameters">
        <FormItem v-for="(slot, index) in slots" :key="slot.id" :name="['values', slot.id]" :label="`${index + 1}. ${slot.parameter.name}`"
          :required="slot.parameter.required" :rules="slot.parameter.required ? [{ required: true, whitespace: true, message: `请输入${slot.parameter.name}。` }] : []"
          :tooltip="slot.parameter.detail">
          <div class="function-argument-input"><Input v-model:value="draft.values[slot.id]" :placeholder="slot.parameter.example" :aria-label="`函数参数 ${index + 1} ${slot.parameter.name}`" @press-enter="confirm" />
            <Button :disabled="disabled || mainComposing" :aria-label="`选择参数 ${index + 1} 区域`" @click="beginReference(slot.id, slot.parameter.name)">选择区域</Button></div>
          <p class="function-argument-result" :data-function-argument-result="slot.id" :style="{ color: token.colorTextSecondary }">参数值：{{ argumentResult(slot.id) }}</p>
        </FormItem>
        <p v-if="!slots.length" :style="{ color: token.colorTextSecondary }">此函数不需要参数。</p>
      </div>
      <FormItem v-else label="参数或区域" name="text"><TextArea v-model:value="draft.text" :auto-size="{ minRows: 3, maxRows: 8 }" :placeholder="entry?.example" aria-label="函数参数表达式" />
        <Button :disabled="disabled || mainComposing" @click="beginReference()">选择表达式区域</Button>
        <p v-for="(argument, index) in calculationRequest?.arguments" :key="argument.id" class="function-argument-result"
          :data-function-argument-result="argument.id" :style="{ color: token.colorTextSecondary }">参数 {{ index + 1 }}：{{ argumentResult(argument.id) }}</p></FormItem>
      <div class="function-actions">
        <Button v-if="layout?.repeat.length" :disabled="disabled || mainComposing || groupCount >= layout.maximumGroups" @click="changeGroups(1)">添加参数组</Button>
        <Button v-if="layout?.repeat.length" :disabled="disabled || mainComposing || groupCount <= minimumGroups" @click="changeGroups(-1)">移除末组</Button>
        <Button :disabled="disabled || mainComposing || !entry" @click="useExample">使用示例</Button>
      </div>
      <p class="function-preview" :style="{ color: token.colorText, background: token.colorFillTertiary }">{{ preview }}</p>
      <div class="function-calculation" :style="{ borderColor: token.colorBorderSecondary, color: token.colorText }" aria-live="polite" aria-atomic="true">
        <div v-if="calculationState?.status === 'pending'" class="function-calculation-status" data-function-preview-status="pending" role="status">
          <Spin size="small" /><span>正在计算参数与结果…</span></div>
        <p data-function-result>函数结果：{{ sheetFunctionPreviewText(calculationState?.status === 'ready' ? calculationState.result?.functionResult : undefined) }}</p>
        <p data-formula-result>公式结果：{{ sheetFunctionPreviewText(calculationState?.status === 'ready' ? calculationState.result?.formulaResult : undefined) }}</p>
        <Alert v-if="calculationState?.status === 'error'" type="warning" :message="calculationState.error" show-icon data-function-preview-status="error" />
      </div>
      <Alert v-if="localError || error" type="error" :message="localError || error" show-icon />
    </Form>
  </Modal>
  <Modal :open="open && !!referenceTarget && !referenceSuspended" title="选择函数参数区域" :width="420" :mask="false" :scroll-lock="false" :keyboard="false" :footer="null"
    :focusable="{ trap: false, focusTriggerAfterClose: false }" :styles="{ wrapper: { pointerEvents: 'none' }, container: { pointerEvents: 'auto' } }"
    :style="{ top: '120px', marginInlineEnd: '24px', marginInlineStart: 'auto', maxWidth: 'calc(100vw - 32px)' }"
    :after-open-change="afterReferenceOpen" @cancel="finishReference(false)">
    <div v-if="referenceTarget" ref="referenceRoot"
    @input.capture="captureReference" @select.capture="captureReference" @keyup.capture="captureReference" @click.capture="captureReference"
    @compositionstart.capture="referenceComposition($event, true)" @compositionend.capture="referenceComposition($event, false)"
    @keydown="referenceKeydown">
    <Form :model="{ referenceValue }" layout="vertical" :disabled="disabled" @submit.prevent>
      <FormItem name="referenceValue" :label="referenceTarget.label"><Input v-model:value="referenceValue" aria-label="函数区域引用" @press-enter="finishReference(true, $event)" /></FormItem>
      <div class="function-actions"><Button type="primary" :disabled="disabled || referenceComposing" @click="finishReference(true)">完成区域选择</Button>
        <Button :disabled="referenceComposing" @click="finishReference(false)">取消区域选择</Button>
        <Tooltip v-if="showExternalReference" title="选择外部工作簿引用">
          <Button aria-label="选择外部工作簿引用" :disabled="!externalReferenceAvailable || disabled || referenceComposing"
            @mousedown.prevent @click="emit('pick-external-reference')"><Link2 :size="15" /></Button>
        </Tooltip>
      </div>
    </Form>
    </div>
  </Modal>
</template>

<style scoped>
.function-selectors { display: grid; grid-template-columns: minmax(140px, 1fr) minmax(260px, 2fr); gap: 12px; }
.function-argument-input { display: flex; align-items: center; gap: 4px; }
.function-argument-input > .ant-input { min-width: 0; }
.function-description { white-space: pre-wrap; max-height: 120px; overflow: auto; }
.function-parameters { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 16px; max-height: min(420px, 50vh); overflow: auto; padding: 2px; }
.function-actions { display: flex; flex-wrap: wrap; gap: 8px; }
.function-preview { padding: 10px 12px; border-radius: 6px; font-family: monospace; overflow-wrap: anywhere; white-space: pre-wrap; }
.function-argument-result { margin: 6px 0 0; font-family: monospace; overflow-wrap: anywhere; white-space: pre-wrap; }
.function-calculation { border: 1px solid; border-radius: 6px; padding: 8px 12px; margin-bottom: 12px; overflow-wrap: anywhere; }
.function-calculation p { margin: 4px 0; font-family: monospace; white-space: pre-wrap; }
.function-calculation-status { display: flex; align-items: center; gap: 8px; margin-bottom: 6px; }
@media (max-width: 560px) { .function-selectors, .function-parameters { grid-template-columns: minmax(0, 1fr); } }
</style>
