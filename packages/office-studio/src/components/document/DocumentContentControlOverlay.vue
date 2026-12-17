<script setup lang="ts">
import { DocControlType } from '../../domain/document-kinds'
import { computed, nextTick, onBeforeUnmount, reactive, ref, shallowRef, watch } from 'vue'
import { Alert, AutoComplete, Button, Checkbox, DatePicker, Form, FormItem, Input, Popover, Radio, Select, TextArea, Tooltip, theme } from 'antdv-next'
import type { FormInstance } from 'antdv-next'
import dayjs from 'dayjs'
import { CalendarDays, ChevronDown, Pencil } from 'lucide-vue-next'
import type { DocumentContentControl, DocumentModel } from '../../domain/model'
import type { DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import { sameDocumentBlockHost } from '../../features/document/model/document-block-host'
import type { DocumentInputSession } from '../../features/document/model/document-input-session'
import { effectiveNativeDocumentProtectionMode } from '../../features/document/model/document-review-protection'
import { contentControlText } from '../../features/document/services/content-controls'
import { assertDocumentTextFormInput } from '../../features/document/services/document-text-form-format'
import { sameTarget, type DocumentSelection } from '../../features/document/model/document-model'
import { sameDocumentTableViewSelection } from '../../features/document/model/document-table-selection'
import type { DocumentLayout, LayoutRect } from '../../features/document/layout/document-layout-types'
import { contentControlFragmentVisibleRect, contentControlSelectionAtFragment, documentContentControlValueAnchor, type DocumentContentControlGeometry, type DocumentContentControlHighlightTarget, type LayoutContentControlFragment } from '../../features/document/layout/content-control-geometry'
import { sceneOffset, type DocumentViewport } from '../../features/document/rendering/document-scene'
import { contentControlValueCommandState, contentControlSignatureCommandState } from '../../features/document/commands/content-control-command-state'
import { isDocumentNativeSignatureField } from '../../features/document/services/document-native-signature-field'
import type { DocumentContentControlCommandRequest, DocumentContentControlPopupMode, DocumentContentControlSelectionRequest, DocumentContentControlValueCommand } from '../../features/document/commands/content-control-command-types'
import { contentControlDisplayColor, formatContentControlDate, validContentControlIsoDate } from '../../features/document/services/content-control-presentation'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'

const props = defineProps<{
  source: DocumentModel
  model: DocumentModel
  layout: DocumentLayout
  geometries: DocumentContentControlGeometry[]
  selection: DocumentSelection
  viewport: DocumentViewport
  activeControlId?: string
  valueTarget?: DocumentContentControlHighlightTarget
  valueSelected?: boolean
  popupMode?: DocumentContentControlPopupMode
  host?: DocumentAuxiliaryBlockHost
  permission?: DocumentPermissionContext
  disabled?: boolean
  inactive?: boolean
  captureInputSession?: (sourceModel?: DocumentModel) => DocumentInputSession | undefined
}>()
const emit = defineEmits<{
  selection: [request: DocumentContentControlSelectionRequest]
  'anchor-hover': [hovered: boolean]
  command: [request: DocumentContentControlCommandRequest]
  signature: [request: DocumentContentControlSelectionRequest]
  focus: [request: DocumentContentControlSelectionRequest]
  notify: [message: string]
}>()
const { token } = theme.useToken()
const form = ref<Pick<FormInstance, 'validateFields'>>()
const editorInput = ref<{ focus: () => void }>()
const editor = shallowRef<{ request: DocumentContentControlSelectionRequest; control: DocumentContentControl; anchorKey: string }>()
const draft = reactive({ value: '' })
const validationError = ref('')
const saving = ref(false)
const editorComposing = ref(false)
let interactionVersion = 0
function isValueForm(value: unknown): value is Pick<FormInstance, 'validateFields'> {
  return value !== null && typeof value === 'object' && 'validateFields' in value && typeof value.validateFields === 'function'
}
function isFocusable(value: unknown): value is { focus: () => void } {
  return value !== null && typeof value === 'object' && 'focus' in value && typeof value.focus === 'function'
}
function setForm(value: unknown) { form.value = isValueForm(value) ? value : undefined }
function setEditorInput(value: unknown) { editorInput.value = isFocusable(value) ? value : undefined }
const themeStyle = computed(() => ({ '--sdt-primary': token.value.colorPrimary, '--sdt-background': token.value.colorBgElevated,
  '--sdt-border': token.value.colorBorder, '--sdt-text': token.value.colorText, '--sdt-secondary': token.value.colorTextSecondary }))
const offset = computed(() => sceneOffset(props.layout, props.viewport))
const scale = computed(() => props.viewport.zoom / 100)
const label = (control: DocumentContentControl) => control.alias || control.title || control.tag || (isDocumentNativeSignatureField(control) ? '签名字段' : undefined) || ({ richText: '富文本控件', text: '纯文本控件',
  checkbox: '复选框控件', date: '日期控件', dropDownList: '下拉列表控件', comboBox: '组合框控件', picture: '图片控件', group: '分组控件',
  repeatingSection: '重复节', repeatingSectionItem: '重复节项', docPartObj: '文档部件控件' }[control.type])
const keyFor = (geometry: DocumentContentControlGeometry, fragment: LayoutContentControlFragment) => `${geometry.control.id}:${fragment.page}:${fragment.startOffset}:${fragment.y}`
function visible(fragment: LayoutContentControlFragment) {
  const rect = contentControlFragmentVisibleRect(fragment), k = scale.value, off = offset.value
  return rect && off.x + (rect.x + rect.width) * k > 0 && off.x + rect.x * k < props.viewport.width
    && off.y + (rect.y + rect.height) * k > 0 && off.y + rect.y * k < props.viewport.height
}
const selectedLabel = computed(() => {
  const geometry = !props.inactive && props.geometries.find(geometry => geometry.control.id === props.activeControlId)
  if (!geometry || geometry.control.appearance === 'hidden') return
  const fragments = geometry.fragments.filter(visible)
  const fragment = fragments.find(fragment => fragment.page === props.selection.focus.pageAffinity) ?? fragments[0]
  return fragment && { geometry, fragment }
})
const textInput = (control: DocumentContentControl) => control.type === DocControlType.Text || control.type === DocControlType.RichText
const valueAnchor = computed(() => {
  if (props.inactive || props.disabled || !props.valueTarget) return
  const anchor = documentContentControlValueAnchor(props.geometries, props.valueTarget,
    { width: props.viewport.width, height: props.viewport.height, scale: scale.value, offset: offset.value },
    effectiveNativeDocumentProtectionMode(props.source) === 'forms')
  if (!anchor || !state(anchor.geometry.control).available) return
  // Switching from hover to selection of this physical replica keeps the same Popover alive.
  return { ...anchor, key: JSON.stringify([anchor.geometry.control.id, anchor.fragment.page]) }
})
type ValueAnchor = NonNullable<typeof valueAnchor.value>
const checkboxes = computed(() => props.inactive ? [] : props.geometries.filter(geometry => geometry.control.type === DocControlType.Checkbox)
  .flatMap(geometry => geometry.fragments.filter(visible).map(fragment => ({ geometry, fragment, key: keyFor(geometry, fragment) }))))

function rectStyle(fragment: LayoutContentControlFragment) {
  const rect = contentControlFragmentVisibleRect(fragment)!, k = scale.value, off = offset.value
  return { left: `${off.x + rect.x * k}px`, top: `${off.y + rect.y * k}px`, width: `${rect.width * k}px`, height: `${rect.height * k}px` }
}
function labelStyle(fragment: LayoutContentControlFragment) {
  const rect = contentControlFragmentVisibleRect(fragment)!, k = scale.value, off = offset.value
  return { left: `${Math.max(0, Math.min(props.viewport.width - 112, off.x + rect.x * k))}px`,
    top: `${Math.max(0, Math.min(props.viewport.height - 24, off.y + rect.y * k - 24))}px` }
}
function valueButtonStyle({ button, geometry }: { button: LayoutRect; geometry: DocumentContentControlGeometry }) {
  return { left: `${button.x}px`, top: `${button.y}px`, width: `${button.width}px`, height: `${button.height}px`,
    '--sdt-value-color': contentControlDisplayColor(geometry.control, token.value.colorPrimary) }
}
function commandFor(control: DocumentContentControl, value: string | boolean): DocumentContentControlValueCommand {
  return control.type === DocControlType.Checkbox
    ? { id: 'doc.command.set-content-control-checked', params: { controlId: control.id, checked: control.checkbox?.groupKey ? true : Boolean(value) } }
    : control.type === DocControlType.DropDownList || control.type === DocControlType.ComboBox
      ? { id: 'doc.command.select-content-control-item', params: { controlId: control.id, value: String(value) } }
      : { id: 'doc.command.set-content-control-value', params: { controlId: control.id, value: String(value) } }
}
function state(control: DocumentContentControl) {
  if (isDocumentNativeSignatureField(control)) return contentControlSignatureCommandState(props.source, control.id,
    { host: props.host, permission: props.permission, disabled: props.disabled || props.inactive })
  return contentControlValueCommandState(props.source, commandFor(control, control.checked ?? control.value ?? ''),
    { host: props.host, permission: props.permission, disabled: props.disabled || props.inactive })
}
function requestFor(geometry: DocumentContentControlGeometry, fragment: LayoutContentControlFragment): DocumentContentControlSelectionRequest {
  return { controlId: geometry.control.id, selection: contentControlSelectionAtFragment(geometry, fragment), source: props.source,
    host: props.host ? { ...props.host } : undefined, inputSession: props.captureInputSession?.(props.source), mode: 'value' }
}
function requestCurrent(request: DocumentContentControlSelectionRequest) {
  return !props.disabled && !props.inactive && request.source === props.source && sameDocumentBlockHost(request.host, props.host)
    && request.controlId === props.activeControlId && (request.mode ?? 'value') === (props.popupMode ?? 'value')
    && props.model.contentControls?.some(control => control.id === request.controlId)
    && requestSelectionCurrent(request.selection)
    && (!props.captureInputSession || request.inputSession?.valid)
}
function requestSelectionCurrent(selection: DocumentSelection) {
  return sameTarget(props.selection.anchor, selection.anchor) && sameTarget(props.selection.focus, selection.focus)
    && props.selection.anchor.offset === selection.anchor.offset && props.selection.focus.offset === selection.focus.offset
    && props.selection.anchor.pageAffinity === selection.anchor.pageAffinity && props.selection.focus.pageAffinity === selection.focus.pageAffinity
    && sameDocumentTableViewSelection(props.selection.tableSelection, selection.tableSelection)
}
function selectControl(geometry: DocumentContentControlGeometry, fragment: LayoutContentControlFragment) {
  if (props.inactive || props.disabled) return
  emit('selection', requestFor(geometry, fragment))
}
async function checkboxChanged(geometry: DocumentContentControlGeometry, fragment: LayoutContentControlFragment, event: boolean | { target?: { checked?: boolean } }) {
  if (!state(geometry.control).available) return
  const checked = typeof event === 'boolean' ? event : Boolean(event.target?.checked)
  const source = props.source, host = props.host ? { ...props.host } : undefined
  cancelInteraction()
  selectControl(geometry, fragment)
  await nextTick()
  if (source !== props.source || !sameDocumentBlockHost(host, props.host) || !state(geometry.control).available) return
  const request = requestFor(geometry, fragment)
  if (!requestCurrent(request)) return
  emit('command', { ...request, command: commandFor(geometry.control, checked) })
  void nextTick(() => emit('focus', request))
}
async function openEditor(anchor: ValueAnchor) {
  if (valueAnchor.value?.key !== anchor.key || !state(anchor.geometry.control).available) return
  const { geometry, fragment, key } = anchor
  const source = props.source, host = props.host ? { ...props.host } : undefined
  cancelInteraction()
  const version = interactionVersion
  selectControl(geometry, fragment)
  await nextTick()
  if (version !== interactionVersion || source !== props.source || !sameDocumentBlockHost(host, props.host)
    || valueAnchor.value?.key !== key || !state(geometry.control).available) return
  const request = requestFor(geometry, fragment)
  if (!requestCurrent(request)) return
  if (isDocumentNativeSignatureField(geometry.control)) { emit('signature', request); return }
  editor.value = { request, control: geometry.control, anchorKey: key }
  draft.value = geometry.control.showingPlaceholder ? '' : geometry.control.type === DocControlType.Date
    ? geometry.control.dateValue ?? geometry.control.value ?? '' : textInput(geometry.control)
      ? contentControlText(props.model, geometry.control) : geometry.control.value ?? ''
  validationError.value = ''
  await nextTick()
  if (editor.value?.request === request && requestCurrent(request)) editorInput.value?.focus()
}
function valueOpenChanged(open: boolean) {
  if (!open) { if (editor.value) closeEditor(false); return }
  const anchor = valueAnchor.value
  if (anchor && !editor.value) void openEditor(anchor)
}
function openSelectedValue(): boolean {
  const anchor = valueAnchor.value
  if (!props.valueSelected || !anchor) return false
  if (!editor.value) void openEditor(anchor)
  return true
}
function cancelInteraction() { interactionVersion++; editor.value = undefined; validationError.value = ''; editorComposing.value = false; saving.value = false }
function closeEditor(refocus = true) {
  const request = editor.value?.request
  cancelInteraction()
  if (refocus && request) void nextTick(() => emit('focus', request))
}
function updateDraft(value: unknown) { if (typeof value === 'string') draft.value = value }
const pickerDate = computed(() => validContentControlIsoDate(draft.value)
  ? dayjs(draft.value).year(Number(draft.value.slice(0, 4))) : null)
function updateDate(_value: unknown, dateString: string | string[]) { draft.value = typeof dateString === 'string' ? dateString : '' }
const options = computed(() => (editor.value?.control.items ?? []).map(item => ({ value: item.value, label: item.displayText ?? item.value })))
const comboOptions = computed(() => {
  const query = draft.value.trim().toLocaleLowerCase()
  return query ? options.value.filter(option => option.label.toLocaleLowerCase().includes(query) || option.value.toLocaleLowerCase().includes(query)) : options.value
})
const datePreview = computed(() => {
  const control = editor.value?.control
  if (control?.type !== DocControlType.Date || !draft.value) return ''
  try { return formatContentControlDate(draft.value, control.dateFormat, control.dateLocale, control.dateCalendar) }
  catch { return draft.value }
})
const valueRules = computed(() => [{ validator: async (_rule: unknown, value: unknown) => {
  const control = editor.value?.control
  if (!control || typeof value !== 'string') throw new Error('控件值无效。')
  if (control.type === DocControlType.Date && value && !validContentControlIsoDate(value)) throw new Error('请选择有效日期。')
  if (control.type === DocControlType.DropDownList && !control.items?.some(item => item.value === value)) throw new Error('请选择列表中的选项。')
  if (textInput(control)) assertDocumentTextFormInput(control.textForm, value)
} }])
async function submitValue() {
  const current = editor.value
  if (!current || saving.value || editorComposing.value) return
  saving.value = true; validationError.value = ''
  try {
    await form.value?.validateFields()
    if (editor.value !== current || !requestCurrent(current.request)) return
    const command = commandFor(current.control, draft.value)
    const availability = contentControlValueCommandState(props.source, command, { host: props.host, permission: props.permission, disabled: props.disabled })
    if (!availability.available) { validationError.value = availability.reason ?? '无法修改控件值。'; return }
    emit('command', { ...current.request, command })
    if (editor.value === current) closeEditor()
  } catch (reason) {
    // Form owns field validation messages. Other errors remain visible beside the editor.
    if (editor.value === current && reason instanceof Error) validationError.value = reason.message
  } finally { if (editor.value === current) saving.value = false }
}
function editorKeys(event: KeyboardEvent) {
  if (event.isComposing || editorComposing.value || event.keyCode === 229) return
  if (event.key === 'Escape') { event.preventDefault(); closeEditor() }
}
watch(() => props.source, cancelInteraction)
watch(() => props.popupMode, mode => { if (mode === 'properties') cancelInteraction() }, { flush: 'sync' })
watch(() => props.activeControlId, id => { if (editor.value && editor.value.request.controlId !== id) cancelInteraction() }, { flush: 'sync' })
watch(() => props.host, (host, previous) => { if (!sameDocumentBlockHost(host, previous)) cancelInteraction() }, { deep: true })
watch(() => props.permission, () => { if (editor.value && !state(editor.value.control).available) cancelInteraction() }, { deep: true })
watch(() => [props.disabled, props.inactive], ([disabled, inactive]) => { if (disabled || inactive) cancelInteraction() })
watch(() => props.selection, () => {
  const current = editor.value
  if (current && !requestSelectionCurrent(current.request.selection)) cancelInteraction()
}, { deep: true })
watch(() => valueAnchor.value?.key, (key, previous) => {
  if (previous && key !== previous) emit('anchor-hover', false)
  if (editor.value && key !== editor.value.anchorKey) cancelInteraction()
})
onBeforeUnmount(cancelInteraction)
defineExpose({ cancelInteraction, openSelectedValue })
</script>

<template>
  <div class="content-control-overlay" :style="themeStyle" :data-content-control-popup-mode="popupMode ?? 'value'">
    <Tooltip v-for="item in checkboxes" :key="item.key" :title="state(item.geometry.control).reason ?? label(item.geometry.control)">
      <component :is="item.geometry.control.checkbox?.groupKey ? Radio : Checkbox" class="content-control-checkbox" :style="rectStyle(item.fragment)" :data-content-control-id="item.geometry.control.id"
        :checked="item.geometry.control.checked ?? item.geometry.control.checkbox?.checked ?? false" :disabled="!state(item.geometry.control).available"
        :aria-label="label(item.geometry.control)" @pointerdown.stop @dblclick.stop
        @focus="selectControl(item.geometry, item.fragment)" @change="event => checkboxChanged(item.geometry, item.fragment, event)" />
    </Tooltip>
    <Button v-if="valueAnchor && isDocumentNativeSignatureField(valueAnchor.geometry.control)" class="content-control-value-button" size="small"
      :style="valueButtonStyle(valueAnchor)" :data-content-control-id="valueAnchor.geometry.control.id" aria-label="填写签名" aria-haspopup="dialog" aria-keyshortcuts="Alt+ArrowDown"
      :tabindex="valueSelected ? undefined : -1" @pointerdown.stop @dblclick.stop @click="openEditor(valueAnchor)"
      @pointerenter="emit('anchor-hover', true)" @pointerleave="emit('anchor-hover', false)"><template #icon><Pencil :size="14" /></template></Button>
    <Popover v-else-if="valueAnchor" :key="valueAnchor.key" :open="editor?.anchorKey === valueAnchor.key"
      placement="bottomRight" :trigger="['click']" :title="label(valueAnchor.geometry.control)" destroy-on-hidden @open-change="valueOpenChanged">
      <template #content>
        <Form v-if="editor?.anchorKey === valueAnchor.key" :ref="setForm" :model="draft" class="content-control-editor" role="dialog" :aria-label="label(valueAnchor.geometry.control)" :style="themeStyle" layout="vertical"
          @finish="submitValue" @keydown.capture="editorKeys" @keydown.stop @pointerdown.stop @compositionstart="editorComposing = true" @compositionend="editorComposing = false">
          <FormItem name="value" :label="valueAnchor.geometry.control.type === DocControlType.Date ? '选择日期' : valueAnchor.geometry.control.type === DocControlType.ComboBox ? '选择或输入内容' : textInput(valueAnchor.geometry.control) ? '文本内容' : '选择选项'" :rules="valueRules">
            <DatePicker v-if="valueAnchor.geometry.control.type === DocControlType.Date" :ref="setEditorInput" :value="pickerDate" format="YYYY-MM-DD"
              class="content-control-value-input" :aria-label="label(valueAnchor.geometry.control)" @change="updateDate" />
            <Select v-else-if="valueAnchor.geometry.control.type === DocControlType.DropDownList" :ref="setEditorInput" :value="draft.value || undefined" :options="options" :show-search="true"
              option-filter-prop="label" class="content-control-value-input" :aria-label="label(valueAnchor.geometry.control)" @update:value="updateDraft" />
            <AutoComplete v-else-if="valueAnchor.geometry.control.type === DocControlType.ComboBox" :ref="setEditorInput" :value="draft.value" :options="comboOptions" class="content-control-value-input" :aria-label="label(valueAnchor.geometry.control)"
              @update:value="updateDraft" @select="updateDraft" />
            <TextArea v-else-if="valueAnchor.geometry.control.multiLine || valueAnchor.geometry.control.type === DocControlType.RichText" :ref="setEditorInput"
              v-model:value="draft.value" :rows="3" class="content-control-value-input" :aria-label="label(valueAnchor.geometry.control)" />
            <Input v-else :ref="setEditorInput" v-model:value="draft.value" class="content-control-value-input" :aria-label="label(valueAnchor.geometry.control)" />
          </FormItem>
          <p v-if="datePreview" class="content-control-preview">显示：{{ datePreview }}</p>
          <Alert v-if="validationError" type="error" :message="validationError" show-icon />
          <div class="content-control-editor-actions">
            <Button html-type="button" @click="closeEditor()">取消</Button>
            <Button type="primary" html-type="submit" :loading="saving" :disabled="editorComposing">确定</Button>
          </div>
        </Form>
      </template>
      <Button type="default" size="small" class="content-control-value-button" :style="valueButtonStyle(valueAnchor)"
        :data-content-control-id="valueAnchor.geometry.control.id" :data-content-control-page="valueAnchor.fragment.page"
        :data-content-control-origin="valueSelected ? 'selected' : 'hover'" :tabindex="valueSelected ? undefined : -1"
        :aria-label="`编辑${label(valueAnchor.geometry.control)}`" :aria-expanded="editor?.anchorKey === valueAnchor.key"
        aria-haspopup="dialog" aria-keyshortcuts="Alt+ArrowDown" @pointerdown.stop @dblclick.stop
        @pointerenter="emit('anchor-hover', true)" @pointerleave="emit('anchor-hover', false)">
        <template #icon><CalendarDays v-if="valueAnchor.geometry.control.type === DocControlType.Date" :size="14" />
          <Pencil v-else-if="textInput(valueAnchor.geometry.control)" :size="14" /><ChevronDown v-else :size="14" /></template>
      </Button>
    </Popover>
    <Tooltip v-if="selectedLabel" :title="`选择${label(selectedLabel.geometry.control)}`">
      <Button type="text" size="small" class="content-control-label" :style="labelStyle(selectedLabel.fragment)" :aria-label="`选择${label(selectedLabel.geometry.control)}`"
        @pointerdown.stop @click="selectControl(selectedLabel.geometry, selectedLabel.fragment)">{{ label(selectedLabel.geometry.control) }}</Button>
    </Tooltip>
  </div>
</template>

<style scoped>
.content-control-overlay { position: absolute; z-index: 3; inset: 0; overflow: visible; pointer-events: none; color: var(--sdt-text); }
.content-control-checkbox, .content-control-value-button, .content-control-label { position: absolute; pointer-events: auto; }
/* The Canvas paints the persisted Unicode style; antd Checkbox owns focus, keyboard and boolean input. */
.content-control-checkbox { display: block; margin: 0; padding: 0; border-radius: 2px; }
.content-control-checkbox :deep(.ant-checkbox) { position: absolute; inset: 0; width: 100%; height: 100%; }
.content-control-checkbox :deep(.ant-checkbox-inner) { opacity: 0; }
.content-control-checkbox :deep(.ant-checkbox::after) { display: none; }
.content-control-checkbox :deep(.ant-radio) { position: absolute; inset: 0; width: 100%; height: 100%; }
.content-control-checkbox :deep(.ant-radio-inner) { opacity: 0; }
.content-control-checkbox :deep(.ant-radio::after) { display: none; }
.content-control-checkbox:focus-within { outline: 2px solid var(--sdt-primary); outline-offset: 2px; }
.content-control-value-button { padding: 0; border-radius: 3px; color: var(--sdt-value-color); background: var(--sdt-background); }
.content-control-value-button:not(:disabled):hover { border-color: var(--sdt-value-color); color: var(--sdt-value-color); }
.content-control-label { max-width: 112px; height: 24px; overflow: hidden; padding: 0 6px; text-overflow: ellipsis; white-space: nowrap; color: var(--sdt-primary); background: var(--sdt-background); border: 1px solid var(--sdt-border); }
.content-control-editor { width: min(280px, calc(100vw - 48px)); max-height: calc(100dvh - 96px); overflow-x: hidden; overflow-y: auto; overscroll-behavior: contain; color: var(--sdt-text); }
.content-control-editor :deep(.ant-form-item) { margin-bottom: 8px; }
.content-control-value-input { width: 100%; }
.content-control-preview { margin: 0 0 8px; color: var(--sdt-secondary); overflow-wrap: anywhere; }
.content-control-editor-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 12px; }
</style>
