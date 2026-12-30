<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, watch } from 'vue'
import { Alert, Button, Input, Popover, Tooltip, theme } from 'antdv-next'
import type { InputProps, InputTextAreaRef, TextAreaProps } from 'antdv-next'
import { Check, ChevronDown, ChevronUp, Link2, X } from 'lucide-vue-next'
import { sheetCellInputActionForKey } from '../../features/sheet-workbench/sheet-cell-edit-input.ts'
import { replaceSheetCellInputSelection } from '../../features/sheet-workbench/sheet-cell-edit-input.ts'
import { createSheetCellNativeInputBridge, type SheetCellInputBridgeContext } from '../../features/sheet-workbench/sheet-cell-native-input.ts'
import type { SheetCellNativeInputEvent } from '../../features/sheet-workbench/sheet-cell-input-trace.ts'
import { isSheetHyperlinkShortcut } from '../../features/sheet-workbench/sheet-hyperlink.ts'
import { sheetFontFormatCommandForShortcut } from '../../features/sheet-workbench/sheet-font-format-command.ts'
import type { SheetNameDestination } from '../../features/sheet-workbench/sheet-name-destinations.ts'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import { useWorkbenchThemeColorTokens } from '../../platform/workbench-theme-colors'

const props = defineProps<{ address: string; names?: SheetNameDestination[]; nameOwner?: string; value: string; editing: boolean; editSessionId?: string; inputContext?: () => SheetCellInputBridgeContext; keepEditFocus?: (target: Element | null) => boolean; composing?: boolean; error?: string; showExternalReference?: boolean; externalReferenceAvailable?: boolean }>()
const emit = defineEmits<{
  (event: 'update:value', value: string): void
  (event: 'begin', selection?: { start: number; end: number }): void
  (event: 'input-event', value: SheetCellNativeInputEvent): void
  (event: 'format-command', commandId: string): void
  (event: 'format-keydown', value: KeyboardEvent): void
  (event: 'confirm', navigation?: { key: 'Enter' | 'Tab'; shift: boolean }, array?: boolean): void
  (event: 'blur-commit'): void
  (event: 'save'): void
  (event: 'cancel'): void
  (event: 'manage-names'): void
  (event: 'navigate', address: string, choice?: SheetNameDestination): void
  (event: 'focus-grid'): void
  (event: 'composition-change', composing: boolean): void
  (event: 'pick-external-reference'): void
}>()

const addressDraft = ref(props.address)
const addressIme = useSheetMenuComposition()
const namesOpen = ref(false)
const nameSearch = ref('')
const nameScroll = ref(0)
const nameList = ref<HTMLElement>()
const nameMatches = computed(() => nameSearch.value
  ? props.names?.filter(item => item.name.toLowerCase().includes(nameSearch.value)) ?? []
  : props.names ?? [])
const firstName = computed(() => Math.max(0, Math.floor(nameScroll.value / 30) - 6))
const visibleNames = computed(() => nameMatches.value.slice(firstName.value, firstName.value + 25))
let nameTimer: ReturnType<typeof setTimeout> | undefined
function closeNames() {
  clearTimeout(nameTimer)
  namesOpen.value = false
  nameSearch.value = ''
  nameScroll.value = 0
}
function searchNames(value: string) {
  addressDraft.value = value
  clearTimeout(nameTimer)
  if (addressIme.blocked()) return
  nameTimer = setTimeout(() => {
    if (addressIme.blocked() || value !== addressDraft.value) return
    nameSearch.value = value.toLowerCase()
    nameScroll.value = 0
    if (nameList.value) nameList.value.scrollTop = 0
    namesOpen.value = nameMatches.value.length > 0
  }, 100)
}
function endAddressComposition() {
  addressIme.end()
  clearTimeout(nameTimer)
  nameTimer = setTimeout(() => searchNames(addressDraft.value), 0)
}
function chooseName(item: SheetNameDestination) {
  if (addressIme.blocked() || !namesOpen.value) return
  closeNames()
  addressDraft.value = item.name
  emit('navigate', item.name, item)
}
function toggleNames(open: boolean) {
  closeNames()
  if (open && !addressIme.blocked() && !props.editing) namesOpen.value = true
}
watch(() => props.nameOwner, () => { closeNames(); addressIme.reset(); addressDraft.value = props.address })
watch(() => props.names, closeNames)
onBeforeUnmount(closeNames)
const formulaIme = useSheetMenuComposition()
const formulaComposing = formulaIme.composing
const expanded = ref(false)
const root = ref<HTMLElement | null>(null)
const editor = ref<InputTextAreaRef | null>(null)
const nativeEditorKey = ref(0)
// The synchronous callback also owns "no session" while Vue is still flushing the previous props.
const inputSessionId = () => props.inputContext ? props.inputContext().sessionId : props.editSessionId
const nativeInput = createSheetCellNativeInputBridge({ host: 'formula', sessionId: inputSessionId,
  value: () => props.inputContext?.().value ?? props.value, contains: element => Boolean(root.value?.contains(element) && element.closest('.formula-input')),
  emit: event => emit('input-event', event) })
const { token } = theme.useToken()
const palette = useWorkbenchThemeColorTokens()
const formulaDivider = computed(() => palette.value
  ? token.value.colorBgContainer.toLowerCase() === palette.value['gray.800']?.toLowerCase() ? palette.value['gray.600'] : palette.value['gray.200']
  : token.value.colorBorder)
const colors = computed(() => ({
  '--formula-surface': token.value.colorBgContainer,
  '--formula-text': token.value.colorText,
  '--formula-divider': formulaDivider.value,
  '--formula-focus-shadow': `inset 0 0 0 ${token.value.lineWidth}px ${token.value.colorPrimaryHover}, inset 0 0 0 ${token.value.lineWidth + token.value.controlOutlineWidth}px ${token.value.controlOutline}`,
  '--formula-error-shadow': `inset 0 0 0 ${token.value.lineWidthFocus}px ${token.value.colorError}`,
  '--formula-muted': token.value.colorTextSecondary,
}))
// The bar owns its dividers and focus outline. Apply the borderless contract to
// both semantic nodes: TextArea may wrap its native textarea in an affix root.
const nameInputStyles = computed<InputProps['styles']>(() => ({
  root: { height: '100%', minHeight: 0, border: 0, borderRadius: 0, padding: '2px 9px',
    background: 'transparent', color: token.value.colorText, boxShadow: 'none', outline: 'none', fontSize: '12px' },
  input: { minWidth: 0, padding: 0, background: 'transparent', color: token.value.colorText, outline: 'none', fontSize: '12px' },
}))
const formulaInputStyles = computed<TextAreaProps['styles']>(() => ({
  root: { display: 'block', height: '100%', minHeight: 0, border: 0, borderRadius: 0,
    background: 'transparent', boxShadow: 'none', outline: 'none' },
  textarea: { boxSizing: 'border-box', height: '100%', minHeight: 0, border: 0, borderRadius: 0,
    padding: '4px 10px', resize: 'none', background: 'transparent', boxShadow: 'none', outline: 'none',
    color: token.value.colorText, caretColor: token.value.colorPrimary, fontFamily: 'Consolas, "Microsoft YaHei", monospace',
    fontSize: '12px', lineHeight: '19px', whiteSpace: 'pre-wrap', overflowY: 'auto' },
}))
watch(() => props.address, address => { closeNames(); addressIme.reset(); addressDraft.value = address })
watch(() => props.editing, editing => { if (!editing) changeFormulaComposition(false) })
watch(() => props.editSessionId, (sessionId, previous) => {
  // Preserve a pointer/IME-chosen caret while idle focus synchronously opens the first session.
  if (previous || !sessionId) { nativeEditorKey.value++; changeFormulaComposition(false) }
}, { flush: 'sync' })

function changeFormulaComposition(composing: boolean): void {
  if (composing) formulaIme.start()
  else formulaIme.reset()
  emit('composition-change', composing)
}
function onFormulaComposition(event: CompositionEvent, composing: boolean): void {
  const target = event.target
  if (!(target instanceof HTMLTextAreaElement) || !target.closest('.formula-input')) return
  nativeInput.capture(event, composing ? 'compositionstart' : 'compositionend')
  if (composing) changeFormulaComposition(true)
  else {
    // The model receives compositionend immediately. Only keyboard actions
    // remain guarded through the final key event of this turn.
    formulaIme.end()
    emit('composition-change', false)
    const sessionId = inputSessionId(), selection = { start: target.selectionStart ?? 0, end: target.selectionEnd ?? 0 }
    void nextTick(() => nativeInput.reconcile(target, sessionId, selection))
  }
}
function onFormulaFocus(event: FocusEvent): void {
  const target = event.target
  if (!(target instanceof HTMLTextAreaElement) || !root.value?.contains(target)) return
  emit('begin', { start: target.selectionStart ?? target.value.length, end: target.selectionEnd ?? target.value.length })
  nativeInput.capture(event, 'selection')
}
function onFormulaBlur(event: FocusEvent): void {
  if (!props.editing || formulaComposing.value || props.composing) return
  const next = event.relatedTarget
  if (next instanceof Element && (next.closest('.canvas-cell-input, .formula-toolbar') || props.keepEditFocus?.(next))) return
  const sessionId = inputSessionId()
  void nextTick(() => {
    if (!props.editing || inputSessionId() !== sessionId || formulaComposing.value || props.composing) return
    const focused = document.activeElement
    if (focused instanceof Element && (focused.closest('.canvas-cell-input, .formula-toolbar') || props.keepEditFocus?.(focused))) return
    emit('blur-commit')
  })
}
function onFormulaValue(raw?: string | number): void {
  const value = String(raw ?? '')
  if (!inputSessionId()) emit('update:value', value)
}

function onKeydown(event: KeyboardEvent) {
  if (event.defaultPrevented || !(event.target instanceof HTMLElement) || !root.value?.contains(event.target)) return
  if (formulaComposing.value || props.composing || event.isComposing || event.keyCode === 229) {
    if (event.key === 'Enter' && !event.isComposing && event.keyCode !== 229) event.preventDefault()
    return
  }
  emit('format-keydown', event)
  if (event.defaultPrevented) return
  if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === 's') {
    event.preventDefault(); emit('save'); return
  }
  const fontCommand = sheetFontFormatCommandForShortcut(event)
  if (fontCommand) { event.preventDefault(); emit('format-command', fontCommand); return }
  if (isSheetHyperlinkShortcut(event)) {
    event.preventDefault(); emit('format-command', 'sheet.operation.insert-hyperlink'); return
  }
  const action = sheetCellInputActionForKey(event, formulaComposing.value || props.composing)
  if (action === 'cancel') {
    event.preventDefault()
    emit('cancel')
  } else if (action === 'commit' || action === 'commit-array') {
    event.preventDefault(); emit('confirm', undefined, action === 'commit-array')
  } else if (action === 'line-break' && event.target instanceof HTMLTextAreaElement) {
    event.preventDefault()
    const element = event.target, selection = { start: element.selectionStart, end: element.selectionEnd }
    const replacement = inputSessionId() ? nativeInput.replace(element, '\n', selection, 'insertLineBreak', element.value)
      : replaceSheetCellInputSelection(element.value, '\n', selection)
    if (!replacement) return
    if (!inputSessionId()) onFormulaValue(replacement.value)
    const sessionId = inputSessionId()
    void nextTick(() => { if (inputSessionId() === sessionId) focus(replacement.selection) })
  } else if (action !== 'native' && action !== 'line-break') {
    event.preventDefault()
    emit('confirm', { key: action === 'next-column' || action === 'previous-column' ? 'Tab' : 'Enter', shift: action === 'previous-column' || action === 'previous-row' })
  }
}

function onAddressKeydown(event: KeyboardEvent): void {
  if (event.defaultPrevented || addressIme.blocked(event)) return
  if (event.key === 'Enter') {
    event.preventDefault()
    closeNames()
    emit('navigate', addressDraft.value)
  } else if (event.key === 'Escape') {
    event.preventDefault()
    closeNames()
    addressDraft.value = props.address
    emit('focus-grid')
  }
}

function toggleExpanded() {
  const sessionId = inputSessionId()
  expanded.value = !expanded.value
  void nextTick(() => { if (props.editing && inputSessionId() === sessionId) editor.value?.focus() })
}

function startFormula() {
  const address = props.address
  emit('begin')
  const sessionId = inputSessionId()
  void nextTick(() => {
    if (address !== props.address || !props.editing || inputSessionId() !== sessionId) return
    const element = formulaElement()
    if (!props.value && element) {
      if (inputSessionId()) nativeInput.replace(element, '=', { start: 0, end: 0 }, 'insertText', '')
      else emit('update:value', '=')
    }
    editor.value?.focus()
  })
}

function formulaElement(): HTMLTextAreaElement | undefined {
  const native = editor.value?.nativeElement
  const element = native instanceof HTMLTextAreaElement ? native : native?.querySelector('textarea')
  return element instanceof HTMLTextAreaElement ? element : undefined
}
function focus(selection?: { start: number; end: number }) {
  formulaElement()?.focus({ preventScroll: true })
  const element = formulaElement()
  if (element && selection && !formulaComposing.value && !props.composing) element.setSelectionRange(selection.start, selection.end)
  element?.dispatchEvent(new Event('select', { bubbles: true }))
}
defineExpose({ focus })
</script>

<template>
  <div ref="root" dir="ltr" class="formula-toolbar" :class="{ expanded }" :style="colors" data-testid="sheet-formula-bar" @keydown.stop @keydown.capture="nativeInput.capture($event, 'selection')" @keyup.capture="nativeInput.capture($event, 'selection')" @beforeinput.capture="nativeInput.capture($event, 'beforeinput')" @input.capture="nativeInput.capture($event, 'input')" @compositionstart.capture="onFormulaComposition($event, true)" @compositionend.capture="onFormulaComposition($event, false)" @focusin.capture="nativeInput.capture($event, 'selection')" @select.capture="nativeInput.capture($event, 'selection')">
    <div class="name-box-frame" :class="{ 'has-error': error }">
    <Input
      :value="addressDraft"
      @update:value="searchNames"
      class="name-box"
      aria-label="名称框"
      :aria-invalid="Boolean(error)"
      :title="error || '输入定义名称、单元格或范围，例如 A1 或 A1:C8'"
      :status="error ? 'error' : undefined"
      :styles="nameInputStyles"
      variant="borderless"
      @keydown="onAddressKeydown"
      @compositionstart="closeNames(); addressIme.start()"
      @compositionend="endAddressComposition"
      @blur="closeNames"
      @focus="($event.target as HTMLInputElement).select()"
    />
    <Popover v-if="!editing" :open="namesOpen" placement="bottomLeft" trigger="click" :arrow="false"
      :destroy-on-hidden="true" @open-change="toggleNames">
      <template #content>
        <div ref="nameList" class="name-list" data-testid="sheet-name-list" :style="colors" @mousedown.prevent
          @keydown.esc.stop.prevent="closeNames(); emit('focus-grid')" @scroll="nameScroll = ($event.target as HTMLElement).scrollTop">
          <div :style="{ height: `${nameMatches.length * 30}px`, paddingTop: `${firstName * 30}px`, boxSizing: 'border-box' }">
            <Button v-for="item in visibleNames" :key="item.key" class="name-choice" type="text" @click="chooseName(item)">
              <span :title="item.name">{{ item.name }}</span><span :title="item.expression">{{ item.expression }}</span>
            </Button>
          </div>
        </div>
        <Button block type="text" @mousedown.prevent @click="closeNames(); emit('manage-names')">管理名称</Button>
      </template>
      <Button type="text" class="name-toggle" aria-label="定义名称" :aria-expanded="namesOpen" @mousedown.prevent><ChevronDown :size="14" /></Button>
    </Popover>
    </div>
    <div class="formula-actions">
      <Tooltip title="取消编辑（Esc）"><Button type="text" size="small" aria-label="取消编辑" :disabled="!editing" @mousedown.prevent @click="emit('cancel')"><X :size="15" /></Button></Tooltip>
      <Tooltip title="确认编辑（Enter）"><Button type="text" size="small" aria-label="确认编辑" :disabled="!editing || formulaComposing || composing" @mousedown.prevent @click="emit('confirm')"><Check :size="15" /></Button></Tooltip>
      <Tooltip title="编辑公式"><Button type="text" size="small" aria-label="编辑公式" @mousedown.prevent @click="startFormula"><span class="formula-symbol">fx</span></Button></Tooltip>
      <Tooltip v-if="showExternalReference" title="选择外部工作簿引用"><Button type="text" size="small" aria-label="选择外部工作簿引用" :disabled="!externalReferenceAvailable || formulaComposing || composing" @mousedown.prevent @click="emit('pick-external-reference')"><Link2 :size="15" /></Button></Tooltip>
    </div>
    <div class="formula-editor-frame">
    <Input.TextArea
      :key="nativeEditorKey"
      ref="editor"
      class="formula-input"
      aria-label="公式编辑"
      :rows="expanded ? 3 : 1"
      :auto-size="false"
      :styles="formulaInputStyles"
      :change-on-composing="true"
      variant="borderless"
      spellcheck="false"
      @focus="onFormulaFocus"
      @blur="onFormulaBlur"
      @update:value="onFormulaValue"
      @keydown="onKeydown"
      :value="value"
    />
    </div>
    <Tooltip :title="expanded ? '折叠公式栏' : '展开公式栏'">
      <Button class="formula-expand" type="text" size="small" :aria-label="expanded ? '折叠公式栏' : '展开公式栏'" :aria-expanded="expanded" @mousedown.prevent @click="toggleExpanded"><component :is="expanded ? ChevronUp : ChevronDown" :size="14" /></Button>
    </Tooltip>
    <Alert v-if="error" class="formula-error" type="error" :title="error" show-icon />
  </div>
</template>

<style scoped>
.formula-toolbar { position: relative; display: flex; box-sizing: border-box; flex: 0 0 auto; min-width: 0; height: 28px; transition: height 150ms linear; align-items: flex-start; border-bottom: 1px solid var(--formula-divider); color: var(--formula-text); background: var(--formula-surface); }
.formula-toolbar.expanded { height: 80px; }
@media (prefers-reduced-motion: reduce) { .formula-toolbar { transition: none; } }
.name-box-frame { display: flex; align-items: center; flex: 0 0 100px; box-sizing: border-box; width: 100px; height: 100%; min-width: 0; border-inline-end: 1px solid var(--formula-divider); }
.name-box-frame:focus-within, .formula-editor-frame:focus-within { box-shadow: var(--formula-focus-shadow); }
.name-box-frame.has-error { box-shadow: var(--formula-error-shadow); }
.name-box { flex: 1; min-width: 0; width: 100%; }
.name-toggle { height: 100%; width: 22px; flex: none; padding: 0; }
.name-list { width: min(300px, 85vw); max-height: 360px; overflow-y: auto; }
.name-choice { width: 100%; display: flex; height: 30px; padding-inline: 8px; font-size: 12px; text-align: start; }
.name-choice > span { flex: 1 1 0; min-width: 0; white-space: nowrap; text-overflow: ellipsis; overflow: hidden; }
.name-choice > span:last-child { color: var(--formula-muted); }
.formula-actions { display: flex; flex: 0 0 auto; height: 100%; align-items: center; justify-content: center; border-inline-end: 1px solid var(--formula-divider); }
.formula-actions :deep(.ant-btn) { display: inline-flex; width: 27px; height: 24px; align-items: center; justify-content: center; padding: 0; }
.formula-symbol { color: var(--formula-muted); font-family: Georgia, serif; font-size: 16px; font-style: italic; }
.formula-editor-frame { flex: 1; min-width: 0; height: 100%; }
.formula-input { width: 100%; }
.formula-expand { display: flex; flex: 0 0 26px; width: 26px; height: 100%; align-items: center; justify-content: center; padding: 0; }
.formula-error { position: absolute; z-index: 8; top: 100%; inset-inline-start: 0; max-width: min(360px, 90vw); }
</style>
