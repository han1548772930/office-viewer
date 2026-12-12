<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from 'vue'
import { Button, Form, FormItem, Input, Popover, Select } from 'antdv-next'
import { Grid2X2 } from 'lucide-vue-next'
import { sheetSingleRangeLocales } from '../../i18n/sheets/locales/single-range.ts'
import type { RenderRect } from '../../rendering/contracts.ts'
import type { SheetHyperlinkFormLabels, SheetHyperlinkLabels } from '../../i18n/sheets/locales/hyperlink.ts'
import type { SheetRichTextHyperlink } from '../../features/sheet-workbench/sheet-cell-rich-text-hyperlinks.ts'
import { hyperlinkRangeLabel, hyperlinkEditorKind, hyperlinkRangeTarget, type LinkEditorKind, type LinkEditorOption } from '../../features/sheet-workbench/sheet-hyperlink-editor.ts'

const props = defineProps<{
  anchor?: RenderRect; picking: boolean; locale: string; owner: string; sheetId: string; cellKey: string
  editing: boolean; showLabel: boolean; disabled: boolean; removable: boolean; error: string
  form: SheetHyperlinkFormLabels; labels: SheetHyperlinkLabels; links: SheetRichTextHyperlink[]; offset?: number
  options: { worksheet: LinkEditorOption[]; definedName: LinkEditorOption[] }
}>()
const target = defineModel<string>('target', { required: true })
const display = defineModel<string>('display', { required: true })
const tooltip = defineModel<string>('tooltip', { required: true })
const emit = defineEmits<{ pick: [initial: string, accept: (value: string) => void]; select: [value: unknown]; submit: []; cancel: [restoreFocus: boolean]; remove: []; open: []; clearError: [] }>()
const pickTitle = computed(() => (sheetSingleRangeLocales[props.locale] ?? sheetSingleRangeLocales['en-US']!).buttonTooltip)
const popover = ref<{ forceAlign(): void }>()
const panel = ref<HTMLElement>()
const kind = ref<LinkEditorKind>(hyperlinkEditorKind(target.value))
const typeOptions = computed(() => (['link', 'range', 'worksheet', 'definedName'] as const).map(value => ({ value, label: props.form[value] })))
const validation = ref('')
const address = ref(hyperlinkRangeLabel(target.value, props.options.worksheet))
const composing = ref(false)
const selectOpen = ref(false)
let autoLabel = !display.value || display.value === address.value
let focusedOnce = false
const popupContainer = (element: HTMLElement) => panel.value ?? element.parentElement ?? element
function loadTarget() {
  kind.value = hyperlinkEditorKind(target.value)
  address.value = hyperlinkRangeLabel(target.value, props.options.worksheet)
  autoLabel = !display.value || display.value === address.value
  validation.value = ''
}
watch(() => [props.offset, props.editing] as const, (next, old) => {
  if (next[0] !== old[0] || next[1] !== old[1]) loadTarget()
})
watch(() => props.anchor, anchor => {
  if (anchor) popover.value?.forceAlign()
  else { selectOpen.value = false; composing.value = false; focusedOnce = false }
}, { flush: 'post' })
function focusFirst() {
  if (!props.anchor || focusedOnce || !panel.value) return
  const owner = document.activeElement?.closest('[data-ribbon-editor-owner]')?.getAttribute('data-ribbon-editor-owner')
  if (owner && owner !== props.owner) return
  const input = panel.value.querySelector<HTMLElement>('[data-link-initial] input, input[data-link-initial]')
  if (input) { input.focus({ preventScroll: true }); focusedOnce = true }
}
watch(panel, () => { void nextTick(focusFirst) }, { flush: 'post' })
function outside(event: Event) {
  if (props.picking) return
  if (panel.value && event.composedPath().includes(panel.value)) return
  emit('cancel', false)
}
function onEscape(event: KeyboardEvent) {
  if (props.picking || event.key !== 'Escape' || composing.value || event.isComposing || event.keyCode === 229 || selectOpen.value) return
  if (!panel.value || !event.composedPath().includes(panel.value)) return
  event.preventDefault(); event.stopPropagation(); emit('cancel', true)
}
onMounted(() => {
  document.addEventListener('pointerdown', outside, true)
  document.addEventListener('contextmenu', outside, true)
  document.addEventListener('keydown', onEscape, true)
  void nextTick(focusFirst)
})
onBeforeUnmount(() => {
  document.removeEventListener('pointerdown', outside, true)
  document.removeEventListener('contextmenu', outside, true)
  document.removeEventListener('keydown', onEscape, true)
})
function clearError() { validation.value = ''; emit('clearError') }
function changeKind(value: unknown) {
  if (!typeOptions.value.some(option => option.value === value) || value === kind.value) return
  kind.value = value as LinkEditorKind
  address.value = ''; target.value = ''; clearError()
}
function changePayload(value: unknown) {
  if (typeof value !== 'string') return
  address.value = value
  target.value = kind.value === 'range' ? hyperlinkRangeTarget(value, props.sheetId) : value
  const label = kind.value === 'link' || kind.value === 'range' ? value : props.options[kind.value].find(item => item.value === value)?.label
  if (props.showLabel && label && (autoLabel || !display.value)) { display.value = label; autoLabel = true }
  clearError()
}
function pickRange() {
  if (props.disabled || props.picking || composing.value || kind.value !== 'range') return
  emit('pick', address.value, changePayload)
}
function changeLabel(value: unknown) {
  if (typeof value !== 'string') return
  display.value = value; autoLabel = false; clearError()
}
function submit() {
  if (props.disabled || composing.value || selectOpen.value || !props.anchor) return
  if (props.showLabel && !display.value.trim()) { validation.value = props.form.inputError; return }
  if (!target.value.trim()) { validation.value = kind.value === 'link' || kind.value === 'range' ? props.form.inputError : props.form.selectError; return }
  emit('submit')
}
function keydown(event: KeyboardEvent) {
  if (event.key !== 'Enter' || event.isComposing || event.keyCode === 229 || composing.value || selectOpen.value
    || !(event.target instanceof HTMLInputElement) || event.target.closest('.ant-select')) return
  event.preventDefault(); submit()
}
</script>

<template>
  <Popover v-if="anchor" ref="popover" :open="true" :trigger="[]" placement="bottomLeft" :arrow="false" :auto-adjust-overflow="true"
    :align="{ overflow: { shiftX: true, adjustX: true, adjustY: true } }" :styles="{ container: { padding: '0' } }">
    <span class="sheet-link-editor-anchor" aria-hidden="true" :data-sheet-link-cell="cellKey"
      :style="{ left: `${anchor.x}px`, top: `${anchor.y}px`, width: `${anchor.width}px`, height: `${anchor.height}px` }" />
    <template #content>
      <div ref="panel" class="sheet-link-editor" role="dialog" :aria-label="editing ? '编辑超链接' : '插入超链接'"
        :data-ribbon-editor-owner="owner" @keydown.stop="keydown" @pointerdown.stop @contextmenu.stop
        @compositionstart="composing = true" @compositionend="composing = false">
        <Form layout="vertical" size="small" @submit.prevent>
          <FormItem v-if="links.length > 1 || links.length && !editing" label="已有链接">
            <Select :value="editing ? offset : undefined" aria-label="已有链接" :get-popup-container="popupContainer"
              :options="links.map((item, index) => ({ value: item.start, label: `${index + 1}. ${item.display} · ${item.target}` }))"
              @open-change="selectOpen = $event" @change="value => emit('select', value)" />
          </FormItem>
          <FormItem v-if="showLabel" :label="form.label" data-link-initial>
            <Input :value="display" aria-label="显示文字" :placeholder="form.labelPlaceholder" @update:value="changeLabel" />
          </FormItem>
          <FormItem :label="form.tooltip">
            <Input v-model:value="tooltip" :aria-label="form.tooltip" :maxlength="255" />
          </FormItem>
          <FormItem :label="form.type">
            <Select :value="kind" :aria-label="form.type" :options="typeOptions" :get-popup-container="popupContainer"
              @open-change="selectOpen = $event" @change="changeKind" />
          </FormItem>
          <FormItem :validate-status="validation || error ? 'error' : undefined" :help="validation || error || undefined"
            :data-link-initial="showLabel ? undefined : ''">
            <Input v-if="kind === 'link' || kind === 'range'" :value="address" dir="ltr" :aria-label="kind === 'link' ? '链接地址' : form.range"
              :placeholder="kind === 'link' ? form.linkPlaceholder : form.range" allow-clear @update:value="changePayload">
              <template v-if="kind === 'range'" #suffix>
                <Button type="text" size="small" :aria-label="pickTitle" :disabled="disabled || composing" @pointerdown.prevent @click="pickRange"><Grid2X2 :size="16" /></Button>
              </template>
            </Input>
            <Select v-else :value="target || undefined" :aria-label="form[kind]" :options="options[kind]" :get-popup-container="popupContainer"
              @open-change="selectOpen = $event" @change="changePayload" />
          </FormItem>
          <div class="sheet-link-actions">
            <Button v-if="editing" type="text" :aria-label="labels.open" @click="emit('open')">{{ labels.open }}</Button>
            <Button v-if="editing" type="text" danger :disabled="!removable" @click="emit('remove')">{{ labels.remove }}</Button>
            <Button @click="emit('cancel', true)">{{ form.cancel }}</Button>
            <Button type="primary" :disabled="disabled || composing" @click="submit">{{ form.ok }}</Button>
          </div>
        </Form>
      </div>
    </template>
  </Popover>
</template>

<style scoped>
.sheet-link-editor-anchor { position: absolute; pointer-events: none; }
.sheet-link-editor { position: relative; box-sizing: border-box; width: min(296px, calc(100vw - 24px)); padding: 12px; }
.sheet-link-editor :deep(.ant-form-item) { margin-bottom: 8px; }
.sheet-link-editor :deep(.ant-form-item-label) { padding-bottom: 4px; }
.sheet-link-actions { display: flex; flex-wrap: wrap; justify-content: flex-end; gap: 8px; }
</style>
