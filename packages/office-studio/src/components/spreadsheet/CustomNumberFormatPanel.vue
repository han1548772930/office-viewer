<script setup lang="ts">
import { computed, inject, nextTick, onBeforeUnmount, ref, useId, watch, watchPostEffect } from 'vue'
import { Alert, Button, Card, Form, FormItem, Input, InputNumber, Menu, Select, Tooltip, theme } from 'antdv-next'
import type { MenuInfo, MenuRef } from 'antdv-next'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import { X } from 'lucide-vue-next'
import { previewCustomNumberFormat, validateCustomNumberFormat } from '../../features/sheet-workbench/custom-number-format.ts'
import { renderSheetNumberFormat } from '../../features/sheet-workbench/number-format-render.ts'
import { setNumberFormatDecimalPlaces } from '../../features/sheet-workbench/number-format-pattern.ts'
import {
  createSheetNumberFormatDraft, isSheetNumberFormatCategory, orderNumberFormatPreferences, readSheetNumberFormatPreferences,
  rememberSheetNumberFormat, SHEET_DATE_FORMAT_PREVIEW_VALUE, SHEET_GROUPED_NUMBER_PATTERNS, SHEET_NUMBER_FORMAT_CATEGORIES,
  SHEET_NUMBER_FORMAT_PANEL_CURRENCIES, sheetCurrencyNumberPatterns, sheetCustomNumberPatterns, sheetDateNumberPatterns,
  sheetNumberFormatDraftPattern, writeSheetNumberFormatPreferences,
} from '../../features/sheet-workbench/number-format-panel.ts'
import type { SheetNumberFormatPreferences } from '../../features/sheet-workbench/number-format-panel.ts'
import type { CellScalar } from '../../domain/model.ts'
import type { OfficeLocale } from '../../i18n/regional-settings.ts'
import { OfficeDirectionKey, OfficeLocaleKey, OfficeTranslatorKey, useOfficeRegion } from '../../i18n/office-i18n.ts'

const props = withDefaults(defineProps<{
  open: boolean; currentPattern: string; selectionKey?: string; sampleValue?: CellScalar; date1904?: boolean; disabled?: boolean
}>(), { disabled: false, date1904: false })
const emit = defineEmits<{
  'update:open': [value: boolean]; apply: [pattern: string, complete: (applied: boolean) => void]; preview: [pattern: string | undefined]; 'preference-error': [message: string]
}>()
const region = useOfficeRegion()
const locale = inject(OfficeLocaleKey, ref<OfficeLocale>('zh-CN'))
const direction = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr'))
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const { token } = theme.useToken()
const themeStyle = computed(() => ({ '--numfmt-border': token.value.colorBorderSecondary, '--numfmt-secondary': token.value.colorTextSecondary }))
const preferences = ref<SheetNumberFormatPreferences>({ history: [], currencies: [] })
const draft = ref(createSheetNumberFormatDraft('', locale.value, region.value, []))
const pristine = ref(true)
const ime = useSheetMenuComposition()
const { composing } = ime
const draftGeneration = ref(0)
let pendingBlur = false
function resetCustomInput() {
  pendingBlur = false
  ime.reset()
  draftGeneration.value++
}
function previewCustomBlur() {
  if (draft.value.category !== 'custom' || editingDisabled.value) return
  if (composing.value) { pendingBlur = true; return }
  publishPreview()
}
watch(composing, active => {
  if (active || !pendingBlur) return
  pendingBlur = false
  previewCustomBlur()
})
const closeButton = ref<{ $el: HTMLElement }>()
const fieldId = `sheet-number-format-${useId()}`
const negativeMenu = ref<MenuRef>(), dateMenu = ref<MenuRef>(), customMenu = ref<MenuRef>()
watchPostEffect(() => {
  for (const [menu, label] of [[negativeMenu.value, t('sheet.number-format.negative', '负数类型')],
    [dateMenu.value, t('sheet.number-format.date-type', '日期类型')], [customMenu.value, t('sheet.number-format.custom', '自定义格式')]] as const) {
    const list = menu?.menu?.list
    if (list) { list.setAttribute('aria-label', label); list.setAttribute('dir', direction.value) }
  }
})
const storageFailed = ref(false)
const applicationFailed = ref(false)
const applying = ref(false)
const editingDisabled = computed(() => props.disabled || applying.value)
let applicationGeneration = 0
function invalidateApplication(): void { applicationGeneration++; applying.value = false }
const currencies = computed(() => orderNumberFormatPreferences(
  [...SHEET_NUMBER_FORMAT_PANEL_CURRENCIES, draft.value.currency], preferences.value.currencies).map(value => ({ label: value, value })))
const categoryOptions = computed(() => SHEET_NUMBER_FORMAT_CATEGORIES.map(value => ({
  value, label: t('sheet.number-format.' + value, { general: '常规', accounting: '会计', currency: '货币', date: '日期', grouped: '千分位符', custom: '自定义格式' }[value]),
})))
const pattern = computed(() => pristine.value ? props.currentPattern || 'General' : sheetNumberFormatDraftPattern(draft.value))
const validation = computed(() => {
  try { return { pattern: validateCustomNumberFormat(pattern.value).pattern, error: '' } }
  catch (reason) { return { pattern: undefined, error: reason instanceof Error ? reason.message : t('sheet.number-format.invalid', '格式代码无效。') } }
})
const example = computed(() => validation.value.pattern ? previewCustomNumberFormat(validation.value.pattern,
  typeof props.sampleValue === 'number' ? props.sampleValue : 12345678, region.value, props.date1904) : undefined)
const currencyCategory = computed(() => draft.value.category === 'accounting' || draft.value.category === 'currency')
const negativeOptions = computed(() => {
  const patterns = draft.value.category === 'currency' ? sheetCurrencyNumberPatterns(draft.value.currency) : SHEET_GROUPED_NUMBER_PATTERNS
  return patterns.map((value, index) => {
    const sample = renderSheetNumberFormat(-1234.56, setNumberFormatDecimalPlaces(value, draft.value.decimals), props.date1904, region.value)
    return { key: String(index), label: sample?.text.trim() ?? value, color: sample?.color, disabled: editingDisabled.value }
  })
})
const dateOptions = computed(() => sheetDateNumberPatterns(locale.value, draft.value.category === 'date' ? draft.value.pattern : undefined).map(value => ({
  key: value, label: previewCustomNumberFormat(value, SHEET_DATE_FORMAT_PREVIEW_VALUE, locale.value) ?? value, disabled: editingDisabled.value,
})))
const customOptions = computed(() => sheetCustomNumberPatterns(locale.value, preferences.value.history).map(value => ({ key: value, label: value, disabled: editingDisabled.value })))
const description = computed(() => t('sheet.number-format.description.' + draft.value.category, {
  general: '常规格式不包含任何特定的数字格式。', accounting: '会计数字格式可对齐货币符号和小数点。',
  currency: '货币格式用于表示一般货币数值。', date: '日期格式将日期和时间系列数值显示为日期值。',
  grouped: '千分位符格式用于一般数字的表示。', custom: '根据现有格式生成自定义数字格式。',
}[draft.value.category]))

function publishPreview(): void {
  if (composing.value || applying.value) return
  applicationFailed.value = false
  if (!props.open || props.disabled) { emit('preview', undefined); return }
  emit('preview', validation.value.pattern)
}
function onCustomPatternEnter(event: KeyboardEvent): void {
  if (event.defaultPrevented || ime.blocked(event)) return
  publishPreview()
}
function changeCategory(value: unknown): void {
  if (editingDisabled.value || !isSheetNumberFormatCategory(value)) return
  resetCustomInput()
  draft.value = createSheetNumberFormatDraft(props.currentPattern, locale.value, region.value, preferences.value.currencies, value)
  pristine.value = false
  publishPreview()
}
function changeDecimals(value: number | string | null): void {
  const decimals = value ?? 0
  if (editingDisabled.value || typeof decimals !== 'number' || !Number.isFinite(decimals)) return
  draft.value.decimals = Math.max(0, Math.min(20, Math.floor(decimals)))
  pristine.value = false
  publishPreview()
}
function changeCurrency(value: unknown): void {
  if (editingDisabled.value || typeof value !== 'string' || !currencies.value.some(option => option.value === value)) return
  draft.value.currency = value
  draft.value.negative = 0
  draft.value.pattern = ''
  pristine.value = false
  publishPreview()
}
function chooseNegative({ key }: MenuInfo): void {
  if (draft.value.category !== 'currency' && draft.value.category !== 'grouped') return
  const index = Number(key)
  if (editingDisabled.value || !Number.isSafeInteger(index) || index < 0 || index >= negativeOptions.value.length) return
  draft.value.negative = index
  draft.value.pattern = ''
  pristine.value = false
  publishPreview()
}
function choosePattern({ key }: MenuInfo): void {
  if (editingDisabled.value) return
  const selected = String(key)
  const options = draft.value.category === 'date' ? dateOptions.value : draft.value.category === 'custom' ? customOptions.value : []
  if (!options.some(option => option.key === selected)) return
  if (draft.value.category === 'custom' && composing.value) resetCustomInput()
  draft.value.pattern = selected
  pristine.value = false
  publishPreview()
}
function changeCustomPattern(value: string): void {
  if (editingDisabled.value || draft.value.category !== 'custom') return
  applicationFailed.value = false
  draft.value.pattern = value
  pristine.value = false
}
function close(): void {
  if (applying.value) return
  invalidateApplication()
  resetCustomInput()
  emit('preview', undefined)
  emit('update:open', false)
}
function onKeydown(event: KeyboardEvent): void {
  if (event.defaultPrevented || ime.blocked(event)) return
  if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); close() }
}
function apply(): void {
  if (!props.open || editingDisabled.value || composing.value || !validation.value.pattern) return
  const selected = validation.value.pattern, selection = props.selectionKey, custom = draft.value.category === 'custom', generation = ++applicationGeneration
  let completed = false
  applying.value = true
  applicationFailed.value = false
  emit('apply', selected, applied => {
    if (completed) return
    completed = true
    if (generation !== applicationGeneration || !props.open || props.disabled || props.selectionKey !== selection) return
    applying.value = false
    if (!applied) { applicationFailed.value = true; return }
    preferences.value = rememberSheetNumberFormat(preferences.value, selected, custom)
    try { if (typeof window !== 'undefined') writeSheetNumberFormatPreferences(window.localStorage, preferences.value) }
    catch { emit('preference-error', t('sheet.number-format.preference-error', '格式已应用，但此浏览器未能保存格式偏好。')) }
    close()
  })
}
watch([() => props.open, () => props.currentPattern, () => props.selectionKey], async ([open, _pattern, selection], previous, onCleanup) => {
  const sameOwner = open && previous?.[0] && selection === previous[2]
  // A successful command publishes its pattern before its asynchronous receipt.
  if (applying.value && sameOwner) return
  if (!sameOwner) invalidateApplication()
  let active = true
  onCleanup(() => { active = false })
  emit('preview', undefined)
  resetCustomInput()
  if (!open) return
  storageFailed.value = false
  applicationFailed.value = false
  try { preferences.value = readSheetNumberFormatPreferences(typeof window === 'undefined' ? undefined : window.localStorage) }
  catch { preferences.value = { history: [], currencies: [] }; storageFailed.value = true }
  draft.value = createSheetNumberFormatDraft(props.currentPattern, locale.value, region.value, preferences.value.currencies)
  pristine.value = true
  if (previous?.[0]) return
  await nextTick()
  if (active && props.open) closeButton.value?.$el?.focus({ preventScroll: true })
}, { immediate: true, flush: 'sync' })
watch(() => props.disabled, disabled => { if (disabled) { invalidateApplication(); resetCustomInput(); emit('preview', undefined) } }, { flush: 'sync' })
onBeforeUnmount(() => {
  pendingBlur = false
  invalidateApplication()
  if (props.open) emit('preview', undefined)
})
</script>

<template>
  <Card v-if="open" class="sheet-number-format-panel" size="small" :title="t('sheet.number-format.title', '数字格式')" :style="themeStyle"
    :dir="direction" role="complementary" :aria-label="t('sheet.number-format.title', '数字格式')" @keydown="onKeydown">
    <template #extra>
      <Tooltip :title="t('common.close', '关闭')"><Button ref="closeButton" type="text" size="small" :disabled="applying" :aria-label="t('common.close', '关闭')" @click="close"><X :size="16" aria-hidden="true" /></Button></Tooltip>
    </template>
    <div class="number-format-panel-body">
      <Form :model="draft" layout="vertical" class="number-format-form" @submit.prevent>
        <FormItem :label="t('sheet.number-format.type', '格式类型')" :html-for="`${fieldId}-category`">
          <Select :id="`${fieldId}-category`" :value="draft.category" :options="categoryOptions" :disabled="editingDisabled" :aria-label="t('sheet.number-format.type', '格式类型')" @change="changeCategory" />
        </FormItem>
        <div v-if="currencyCategory || draft.category === 'grouped'" class="number-format-fields">
          <FormItem :label="t('sheet.number-format.decimals', '小数位数')" :html-for="`${fieldId}-decimals`"><InputNumber :id="`${fieldId}-decimals`" :value="draft.decimals" :min="0" :max="20" :step="1" :precision="0" :disabled="editingDisabled" :aria-label="t('sheet.number-format.decimals', '小数位数')" @change="changeDecimals" /></FormItem>
          <FormItem v-if="currencyCategory" :label="t('sheet.number-format.currency-type', '货币类型')" :html-for="`${fieldId}-currency`"><Select :id="`${fieldId}-currency`" :value="draft.currency" :options="currencies" :disabled="editingDisabled" :aria-label="t('sheet.number-format.currency-type', '货币类型')" @change="changeCurrency" /></FormItem>
        </div>
        <FormItem v-if="draft.category === 'currency' || draft.category === 'grouped'" :label="t('sheet.number-format.negative', '负数类型')">
          <Menu ref="negativeMenu" class="number-format-options" :items="negativeOptions" :selected-keys="[String(draft.negative)]" :aria-label="t('sheet.number-format.negative', '负数类型')" @click="chooseNegative">
            <template #labelRender="item"><span class="number-format-choice" :style="{ color: negativeOptions.find(option => option.key === String(item.key))?.color }">{{ item.label }}</span></template>
          </Menu>
        </FormItem>
        <FormItem v-if="draft.category === 'date'" :label="t('sheet.number-format.date-type', '日期类型')">
          <Menu ref="dateMenu" class="number-format-options" :items="dateOptions" :selected-keys="[draft.pattern]" :aria-label="t('sheet.number-format.date-type', '日期类型')" @click="choosePattern" />
        </FormItem>
        <template v-if="draft.category === 'custom'">
          <FormItem :label="t('sheet.number-format.custom', '自定义格式')" :html-for="`${fieldId}-custom`" :validate-status="validation.error ? 'error' : undefined" :help="validation.error || undefined">
            <Input :key="draftGeneration" :id="`${fieldId}-custom`" :value="draft.pattern || (pristine ? currentPattern : '')" :disabled="editingDisabled" :maxlength="255" :aria-label="t('sheet.number-format.pattern-aria', '自定义数字格式代码')"
              @update:value="changeCustomPattern" @blur="previewCustomBlur" @press-enter="onCustomPatternEnter" @compositionstart="ime.start" @compositionend="ime.end" />
          </FormItem>
          <Menu ref="customMenu" class="number-format-options number-format-custom-options" :items="customOptions" :selected-keys="[draft.pattern]" :aria-label="t('sheet.number-format.custom', '自定义格式')" @click="choosePattern" />
        </template>
        <p class="number-format-description">{{ description }}</p>
        <div class="number-format-preview" aria-live="polite"><span>{{ t('sheet.number-format.preview', '预览') }}</span><strong>{{ example ?? t('sheet.number-format.unavailable', '无法预览') }}</strong></div>
        <Alert v-if="validation.error && draft.category !== 'custom'" type="error" :title="validation.error" show-icon />
        <Alert v-if="applicationFailed" type="error" :title="t('sheet.number-format.apply-error', '数字格式未应用，请检查选区后重试。')" show-icon />
        <Alert v-if="storageFailed" type="warning" :title="t('sheet.number-format.preference-read-error', '此浏览器未能读取格式偏好，可继续设置数字格式。')" show-icon />
      </Form>
    </div>
    <div class="number-format-panel-footer">
      <Button :disabled="applying" @click="close">{{ t('sheet.number-format.cancel', '取消') }}</Button>
      <Button type="primary" :loading="applying" :disabled="editingDisabled || composing || Boolean(validation.error)" @click="apply">{{ t('sheet.number-format.confirm', '确认') }}</Button>
    </div>
  </Card>
</template>

<style scoped>
.sheet-number-format-panel { display: flex; height: 100%; min-width: 0; flex-direction: column; border-radius: 0; border-block: 0; border-inline-end: 0; }
.sheet-number-format-panel :deep(.ant-card-body) { display: flex; min-height: 0; flex: 1; flex-direction: column; padding: 16px; }
.number-format-panel-body { min-height: 0; flex: 1; overflow: auto; }
.number-format-form { display: flex; flex-direction: column; gap: 16px; }
.number-format-form :deep(.ant-form-item) { margin-bottom: 0; }
.number-format-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; }
.number-format-fields :deep(.ant-input-number), .number-format-fields :deep(.ant-select) { width: 100%; min-width: 0; }
.number-format-options { max-height: 400px; overflow: auto; border: 1px solid var(--numfmt-border); border-radius: 4px; }
.number-format-options :deep(.ant-menu-item) { height: 32px; margin-block: 2px; line-height: 32px; }
.number-format-custom-options :deep(.ant-menu-title-content) { white-space: normal; overflow-wrap: anywhere; }
.number-format-custom-options :deep(.ant-menu-item) { height: auto; min-height: 32px; line-height: 20px; padding-block: 6px; }
.number-format-description { margin: 0; color: var(--numfmt-secondary); font-size: 13px; line-height: 20px; }
.number-format-preview { display: flex; min-height: 36px; align-items: center; justify-content: space-between; gap: 12px; border: 1px solid var(--numfmt-border); border-radius: 4px; padding: 6px 10px; color: var(--numfmt-secondary); font-size: 12px; }
.number-format-preview strong { overflow-wrap: anywhere; color: inherit; font-size: 14px; font-weight: 500; }
.number-format-panel-footer { display: flex; flex: 0 0 auto; justify-content: flex-end; gap: 8px; padding-top: 20px; }
</style>
