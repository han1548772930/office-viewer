<script setup lang="ts">
import { DocRevisionKind } from '../../domain/document-kinds'
import { Alert, Button, Checkbox, Form, FormItem, InputNumber, Select, Popover, Modal, Menu } from 'antdv-next'
import { CalendarClock, ChevronDown, Hash } from 'lucide-vue-next'
import { computed, inject, ref, watch } from 'vue'
import { headerFooterActionDisabled, headerFooterControlDisabled, headerFooterRequestScopeMatches } from './document-header-footer-capabilities'
import { OfficeTranslatorKey } from '../../i18n/office-i18n'
import { CLASSIC_RIBBON, GRID_RIBBON } from '../../platform/ribbon/ribbon-schema'
import { useRibbonTheme } from '../../platform/ribbon/ribbon-theme'
import { createDocumentDateTimeField } from '../../features/document/services/document-date-time-field'
import '../../platform/ribbon/office-menu-popup.css'

export type HeaderFooterRibbonKind = 'insertion' | 'navigation' | 'options' | 'position'
export interface HeaderFooterRibbonState {
  visible: boolean
  area: 'header' | 'footer'
  disabled: boolean
  requestScope?: number
  sectionDisabled?: boolean
  contentDisabled?: boolean
  refreshDisabled?: boolean
  navigationDisabled?: boolean
  headerDisabled?: boolean
  footerDisabled?: boolean
  canLinkToPrevious: boolean
  linkedToPrevious: boolean
  differentFirstPage: boolean
  differentOddEven: boolean
  marginHeader: number
  marginFooter: number
  locale?: string
  insertDateTime?: (action: Extract<HeaderFooterAction, { action: 'insert-date-time' }>) => boolean
  captureDateTimeFocus?: () => (() => void)
}

export interface HeaderFooterRequestScope { requestScope?: number }
export type HeaderFooterAction = (
  | { action: 'insert-field'; field: 'PAGE' | 'NUMPAGES' }
  | { action: 'insert-date-time'; format: 'short' | 'long' | 'time'; automatic: boolean }
  | { action: 'refresh-fields' }
  | { action: 'navigate'; area: 'header' | 'footer' }
  | { action: 'set-options'; patch: { linkToPrevious?: boolean; differentFirstPage?: boolean; differentOddEven?: boolean; marginHeader?: number; marginFooter?: number } }
) & HeaderFooterRequestScope

const props = defineProps<{ kind: HeaderFooterRibbonKind; state: HeaderFooterRibbonState; classic?: boolean }>()
const emit = defineEmits<{ insert: [value: string] }>()
const themeStyle = useRibbonTheme()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const fieldLabel = (key: string, fallback: string) => t(`doc.header-footer.ribbon.${key}`, fallback)
const controlStyle = computed(() => ({
  '--header-footer-control-height': `${props.classic ? CLASSIC_RIBBON.buttonHeight : GRID_RIBBON.rowHeight}px`,
  '--header-footer-row-gap': `${GRID_RIBBON.rowGap}px`,
}))
const dateFormat = ref<'short' | 'long' | 'time'>('short')
const automaticDateTime = ref(true)
const datePreview = ref(new Date()), dateError = ref('')
const dateFormatOptions = computed(() => (['short', 'long', 'time'] as const).map(value => ({ value,
  label: createDocumentDateTimeField(value, props.state.locale ?? 'zh-CN', datePreview.value).cachedResult })))
let dateClosingFocus: (() => void) | undefined
const area = computed(() => props.state.area)
const pageOpen = ref(false), dateOpen = ref(false)
const pageRequest = ref<HeaderFooterRequestScope>(), dateRequest = ref<HeaderFooterRequestScope>()
const insertionDisabled = computed(() => props.state.disabled || props.state.contentDisabled === true)
const pageControlDisabled = computed(() => headerFooterControlDisabled('insertion', props.state))
const positionDisabled = computed(() => headerFooterControlDisabled('position', props.state))
const pageActionDisabled = computed(() => insertionDisabled.value || !headerFooterRequestScopeMatches(props.state, pageRequest.value))
const dateActionDisabled = computed(() => insertionDisabled.value || !headerFooterRequestScopeMatches(props.state, dateRequest.value))
const refreshActionDisabled = computed(() => headerFooterActionDisabled(props.state, { action: 'refresh-fields' }) || !headerFooterRequestScopeMatches(props.state, pageRequest.value))
const pageItems = computed(() => [
  { key: 'PAGE', label: fieldLabel('currentPage', '当前页码'), disabled: pageActionDisabled.value },
  { key: 'NUMPAGES', label: fieldLabel('totalPages', '总页数'), disabled: pageActionDisabled.value },
  { type: 'divider' as const },
  { key: 'refresh', label: fieldLabel('refreshFields', '更新字段'), disabled: refreshActionDisabled.value },
])
watch(pageOpen, open => { pageRequest.value = open ? { requestScope: props.state.requestScope } : undefined }, { flush: 'sync' })
watch(dateOpen, open => {
  dateRequest.value = open ? { requestScope: props.state.requestScope } : undefined
  if (open) { datePreview.value = new Date(); dateError.value = ''; dateClosingFocus = props.state.captureDateTimeFocus?.() }
}, { flush: 'sync' })
watch([() => props.state.requestScope, () => props.state.visible, insertionDisabled, pageControlDisabled], ([scope, visible, disabled, pageDisabled], [previous]) => {
  if (scope !== previous || !visible) pageOpen.value = dateOpen.value = false
  else { if (disabled) dateOpen.value = false; if (pageDisabled) pageOpen.value = false }
}, { flush: 'sync' })

function emitAction(action: HeaderFooterAction, request: HeaderFooterRequestScope | undefined): void {
  if (!request || !props.state.visible || !headerFooterRequestScopeMatches(props.state, request) || headerFooterActionDisabled(props.state, action)) return
  pageOpen.value = dateOpen.value = false
  emit('insert', JSON.stringify({ ...action, requestScope: request.requestScope }))
}

function run(action: HeaderFooterAction): void {
  emitAction(action, { requestScope: props.state.requestScope })
}

function runPageAction(key: string | number): void {
  if (key !== 'PAGE' && key !== 'NUMPAGES' && key !== 'refresh') return
  emitAction(key === 'refresh' ? { action: 'refresh-fields' } : { action: 'insert-field', field: key }, pageRequest.value)
}

function insertDateTime(): void {
  if (dateActionDisabled.value || !dateRequest.value) return
  const action: Extract<HeaderFooterAction, { action: 'insert-date-time' }> = {
    action: 'insert-date-time', format: dateFormat.value, automatic: automaticDateTime.value, requestScope: dateRequest.value.requestScope,
  }
  if (!props.state.insertDateTime) { emitAction(action, dateRequest.value); return }
  dateError.value = ''
  try {
    if (!props.state.insertDateTime(action)) { dateError.value = fieldLabel('insertFailed', '日期和时间未插入，请检查输入位置和编辑权限。'); return }
    dateClosingFocus = props.state.captureDateTimeFocus?.()
    dateOpen.value = false
  } catch (error) { dateError.value = error instanceof Error ? error.message : fieldLabel('insertFailed', '日期和时间未插入。') }
}

function onDateClosed(): void {
  const focus = dateClosingFocus; dateClosingFocus = undefined
  focus?.()
}

function setOptions(patch: Extract<HeaderFooterAction, { action: 'set-options' }>['patch']): void {
  run({ action: 'set-options', patch })
}

function checkboxValue(value: boolean | { target?: { checked?: boolean } }): boolean {
  return typeof value === 'boolean' ? value : Boolean(value.target?.checked)
}
</script>

<template>
  <div class="header-footer-ribbon-control" :class="{ 'is-classic': classic }" :data-control-kind="kind" :style="[themeStyle, controlStyle]">
    <div v-if="kind === DocRevisionKind.Insertion" class="header-footer-ribbon-control__fields">
      <Popover v-model:open="pageOpen" placement="bottomLeft" trigger="click">
        <Button type="text" size="small" :styles="{ root: { border: 0 } }" :aria-expanded="pageOpen" :disabled="pageControlDisabled" @mousedown.prevent><span class="header-footer-ribbon-control__caption"><Hash :size="14" /><span>{{ fieldLabel('pageNumber', '页码') }}</span><ChevronDown :size="12" /></span></Button>
        <template #content><Menu class="office-command-menu" :selectable="false" :items="pageItems" @click="({ key }) => runPageAction(key)" /></template>
      </Popover>
      <Button type="text" size="small" :styles="{ root: { border: 0 } }" :disabled="insertionDisabled" @mousedown.prevent @click="dateOpen = true"><span class="header-footer-ribbon-control__caption"><CalendarClock :size="14" /><span>{{ fieldLabel('dateTime', '日期和时间') }}</span></span></Button>
      <Modal :closable="{ afterClose: onDateClosed }" v-model:open="dateOpen" destroy-on-hidden :width="360" :title="fieldLabel('dateTime', '日期和时间')" :ok-text="t('common.insert', '插入')" :ok-button-props="{ disabled: dateActionDisabled }"
        :focusable="{ trap: false, focusTriggerAfterClose: false }" @ok="insertDateTime">
        <Form :model="{ format: dateFormat, automatic: automaticDateTime }" layout="vertical" @finish="insertDateTime">
          <FormItem name="format" :label="fieldLabel('dateTime', '日期和时间格式')"><Select v-model:value="dateFormat" :options="dateFormatOptions" :disabled="dateActionDisabled" :aria-label="fieldLabel('dateTime', '日期和时间格式')" /></FormItem>
          <FormItem name="automatic"><Checkbox v-model:checked="automaticDateTime" :disabled="dateActionDisabled">{{ fieldLabel('updateAutomatically', '自动更新') }}</Checkbox></FormItem>
          <Alert v-if="dateError" type="error" :title="dateError" show-icon />
        </Form>
      </Modal>
    </div>

    <template v-else-if="kind === 'navigation'">
      <Button type="text" size="small" :styles="{ root: { border: 0 } }" :disabled="area === 'header' || state.navigationDisabled || state.headerDisabled" @mousedown.prevent @click="run({ action: 'navigate', area: 'header' })">{{ fieldLabel('goToHeader', '转到页眉') }}</Button>
      <Checkbox :checked="state.linkedToPrevious" :disabled="state.disabled || !state.canLinkToPrevious" @change="setOptions({ linkToPrevious: checkboxValue($event) })">{{ t('doc.header-footer.link-previous', '链接到前一节') }}</Checkbox>
      <Button type="text" size="small" :styles="{ root: { border: 0 } }" :disabled="area === 'footer' || state.navigationDisabled || state.footerDisabled" @mousedown.prevent @click="run({ action: 'navigate', area: 'footer' })">{{ fieldLabel('goToFooter', '转到页脚') }}</Button>
    </template>

    <template v-else-if="kind === 'options'">
      <Checkbox :checked="state.differentFirstPage" :disabled="state.disabled" @change="setOptions({ differentFirstPage: checkboxValue($event) })">{{ t('doc.header-footer.different-first', '首页不同') }}</Checkbox>
      <Checkbox :checked="state.differentOddEven" :disabled="state.disabled" @change="setOptions({ differentOddEven: checkboxValue($event) })">{{ t('doc.header-footer.different-odd-even', '奇偶页不同') }}</Checkbox>
    </template>

    <Form v-else layout="horizontal" size="small" :colon="false" class="header-footer-ribbon-control__form" @submit.prevent>
      <FormItem :label="t('doc.header-footer.margin-header', '页眉距顶端')">
        <InputNumber :value="state.marginHeader" :aria-label="t('doc.header-footer.margin-header', '页眉距顶端')" :min="0" :max="200" :precision="1" size="small" :disabled="positionDisabled" @change="setOptions({ marginHeader: Number($event ?? 0) })" />
      </FormItem>
      <FormItem :label="t('doc.header-footer.margin-footer', '页脚距底端')">
        <InputNumber :value="state.marginFooter" :aria-label="t('doc.header-footer.margin-footer', '页脚距底端')" :min="0" :max="200" :precision="1" size="small" :disabled="positionDisabled" @change="setOptions({ marginFooter: Number($event ?? 0) })" />
      </FormItem>
    </Form>
  </div>
</template>

<style scoped>
.header-footer-ribbon-control { display: grid; width: max-content; min-width: 0; align-items: center; gap: var(--header-footer-row-gap) 8px; color: var(--ribbon-text); font-size: 12px; line-height: 16px; white-space: nowrap; }
.header-footer-ribbon-control[data-control-kind="navigation"] { grid-template-rows: repeat(2, var(--header-footer-control-height)); grid-template-columns: auto auto; }
.header-footer-ribbon-control.is-classic, .is-classic .header-footer-ribbon-control__fields, .is-classic .header-footer-ribbon-control__form { display: flex; align-items: center; gap: 8px; }
.header-footer-ribbon-control.is-classic { font-size: 14px; line-height: 20px; }
.header-footer-ribbon-control__fields, .header-footer-ribbon-control__form { display: grid; grid-template-rows: repeat(2, var(--header-footer-control-height)); gap: var(--header-footer-row-gap); padding: 0; margin: 0; }
.header-footer-ribbon-control__form { font-size: inherit; line-height: inherit; }
.header-footer-ribbon-control :deep(.ant-btn) {
  box-sizing: border-box;
  height: var(--header-footer-control-height);
  padding: 0 6px;
  gap: 4px;
  font-size: inherit;
  line-height: inherit;
  color: var(--ribbon-text);
  border-radius: 4px;
}
.header-footer-ribbon-control :deep(.ant-btn:not(:disabled):hover) { background: var(--ribbon-hover-background); }
.header-footer-ribbon-control :deep(.ant-btn:disabled) { color: var(--ribbon-disabled); background: transparent; }
.header-footer-ribbon-control :deep(.ant-btn:focus-visible) { outline: 2px solid var(--ribbon-primary); outline-offset: -2px; }
.header-footer-ribbon-control__caption { display: inline-flex; align-items: center; justify-content: center; gap: 4px; }
.header-footer-ribbon-control__caption :deep(svg) { display: block; flex-shrink: 0; }
.header-footer-ribbon-control :deep(.ant-checkbox-wrapper) { display: inline-flex; height: var(--header-footer-control-height); align-items: center; margin: 0; font-size: inherit; line-height: inherit; }
.header-footer-ribbon-control__form :deep(.ant-form-item) { margin: 0; font-size: inherit; line-height: inherit; }
.header-footer-ribbon-control__form :deep(.ant-form-item-row) {
  display: grid;
  grid-template-columns: minmax(0, 1fr) 92px;
  height: var(--header-footer-control-height);
  align-items: center;
  gap: 8px;
}
.header-footer-ribbon-control__form :deep(.ant-form-item-label), .header-footer-ribbon-control__form :deep(.ant-form-item-control) { min-width: 0; padding: 0; margin: 0; }
.header-footer-ribbon-control__form :deep(.ant-form-item-label > label) { height: var(--header-footer-control-height); font-size: inherit; line-height: inherit; }
.header-footer-ribbon-control__form :deep(.ant-form-item-control-input) { min-height: var(--header-footer-control-height); }
.header-footer-ribbon-control__form :deep(.ant-input-number) { box-sizing: border-box; width: 92px; height: var(--header-footer-control-height); font-size: inherit; line-height: inherit; }
.header-footer-ribbon-control__form :deep(.ant-input-number-input) { height: 100%; padding-block: 0; }
</style>
