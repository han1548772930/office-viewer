<script setup lang="ts">
import { computed, h, inject, ref, useId } from 'vue'
import { Button, Divider, Form, FormItem, Select, Tooltip, theme } from 'antdv-next'
import SheetColorControl from './SheetColorControl.vue'
import SheetBorderLinePreview from './SheetBorderLinePreview.vue'
import SheetBorderIcon from './SheetBorderIcon.vue'
import { sheetColorHex } from '../../features/sheet-workbench/sheet-colors.ts'
import { sheetBorderLabels, sheetBorderStyleLabels, type SheetBorderOptions, type SheetBorderPreset, type SheetBorderStyle } from '../../features/sheet-workbench/sheet-toolbar-format.ts'
import { OfficeDirectionKey, type OfficeTranslator } from '../../i18n/office-i18n.ts'

const presetOrder = Object.keys(sheetBorderLabels) as SheetBorderPreset[]
const fieldId = `sheet-border-${useId()}`
const styleOrder: SheetBorderStyle[] = [
  'thin', 'hair', 'dotted', 'dashed', 'dash-dot', 'dash-dot-dot', 'medium', 'medium-dashed', 'medium-dash-dot',
  'medium-dash-dot-dot', 'thick', 'double',
]

const props = defineProps<{
  value: SheetBorderOptions
  translate: OfficeTranslator
  preset: SheetBorderPreset
  selectedColor?: string | null
  mixed?: boolean
  disabled?: boolean
}>()
const emit = defineEmits<{
  'update:value': [value: SheetBorderOptions]
  insert: [preset: SheetBorderPreset]
}>()

const { token } = theme.useToken()
const direction = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr'))
const focusedPreset = ref<SheetBorderPreset>()
function leavePresets(event: FocusEvent) {
  if (!(event.currentTarget as HTMLElement).contains(event.relatedTarget as Node | null)) focusedPreset.value = undefined
}
function navigatePresets(event: KeyboardEvent) {
  if (props.disabled || event.defaultPrevented || event.shiftKey || event.isComposing || event.altKey || event.metaKey || event.ctrlKey) return
  const buttons = Array.from((event.currentTarget as HTMLElement).querySelectorAll<HTMLButtonElement>('button.border-preset'))
  const button = (event.target as Element).closest<HTMLButtonElement>('button.border-preset')
  const current = button ? buttons.indexOf(button) : -1
  if (current < 0) return
  const step = direction.value === 'rtl' ? -1 : 1
  const targets: Record<string, number> = { ArrowLeft: current - step, ArrowRight: current + step,
    ArrowUp: current - 5, ArrowDown: current + 5, Home: 0, End: buttons.length - 1 }
  const target = targets[event.key]
  if (target === undefined) return
  event.preventDefault(); event.stopPropagation()
  if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
    if (Math.floor(target / 5) !== Math.floor(current / 5)) return
  }
  buttons[target]?.focus({ preventScroll: true })
}
// Accepted command state owns the pen; rejected commands cannot leave local color/style behind.
const selectedColor = computed(() => props.value.color)
const selectedStyle = computed(() => props.value.style)

const styleOptions = computed(() => styleOrder.map(value => {
  const label = props.translate(`sheet.border.style.${value}`, sheetBorderStyleLabels[value])
  return { label: h(SheetBorderLinePreview, { pen: value, label }), title: label, value }
}))
function renderStyleLabel() {
  return h(SheetBorderLinePreview, { pen: selectedStyle.value, label: selectedStyleLabel(), compact: true })
}
function selectedStyleLabel(): string {
  const style = styleOrder.find(value => value === selectedStyle.value)
  return style ? props.translate(`sheet.border.style.${style}`, sheetBorderStyleLabels[style])
    : selectedStyle.value === 'none' ? props.translate('sheet.border.style.none', '无边框线')
      : props.translate('sheet.border.style.slant-dash-dot', '倾斜点划线')
}
const label = (preset: SheetBorderPreset) => props.translate(`sheet.items.sheet.menu.border.${preset}`, sheetBorderLabels[preset])

function updateColor(_commandId: string, value?: string): void {
  const color = sheetColorHex(value)
  if (props.disabled || !color) return
  emit('update:value', { style: selectedStyle.value, color })
}

function updateStyle(value: unknown): void {
  if (props.disabled) return
  const style = styleOrder.find(item => item === value)
  if (style) emit('update:value', { style, color: selectedColor.value })
}

function apply(preset: SheetBorderPreset): void {
  if (props.disabled) return
  emit('insert', preset)
}
</script>

<template>
      <section class="border-selector" :dir="direction" :style="{ '--edge-ink': token.colorText, '--edge-guide': token.colorBorder, '--edge-active': token.colorPrimaryBg, '--edge-control-height': `${token.controlHeightSM}px` }">
        <div class="border-selector-options" role="group" :aria-label="translate('sheet.border.presets', '边框预设')" @keydown="navigatePresets" @focusout="leavePresets">
          <Tooltip v-for="preset in presetOrder" :key="preset" :title="label(preset)" :trigger="['hover', 'focus']">
            <Button type="text" class="border-preset" :disabled="disabled"
              :tabindex="!disabled && preset === (focusedPreset ?? props.preset) ? 0 : -1" @focus="focusedPreset = preset" :aria-label="label(preset)" :aria-pressed="props.preset === preset" @mousedown.prevent @click="apply(preset)">
              <SheetBorderIcon :preset="preset" />
            </Button>
          </Tooltip>
        </div>
        <Divider :style="{ margin: 0 }" />
        <Form class="border-selector-fields" layout="vertical" :disabled="disabled" @submit.prevent>
          <FormItem class="border-color-field" >
            <SheetColorControl field="border" command-id="sheet.command.set-border-color" :title="translate('sheet.border.color', '边框颜色')" :last-color="selectedColor" :selected-color="props.selectedColor" :mixed="mixed" :disabled="disabled" :split="false" @execute="updateColor" />
          </FormItem>
          <FormItem class="border-style-field" :html-for="`${fieldId}-style`">
            <label class="border-style-name" :for="`${fieldId}-style`">{{ translate('sheet.border.line-style', '边框样式') }}</label>
            <Select :id="`${fieldId}-style`" :value="selectedStyle" :label-render="renderStyleLabel" :popup-match-select-width="192" :options="styleOptions" :disabled="disabled" :aria-label="translate('sheet.border.line-style', '边框样式')" size="small" @change="updateStyle" />
          </FormItem>
        </Form>
      </section>
</template>

<style scoped>
.border-selector { box-sizing: border-box; display: grid; padding: 6px; width: min(188px, calc(100vw - 32px)); gap: 8px; color: var(--edge-ink); }
.border-selector-options { display: grid; grid-template-columns: repeat(5, 1fr); justify-items: center; gap: 8px; }
.border-preset[aria-pressed="true"] { background: var(--edge-active); }
.border-preset { display: grid; width: 24px; min-width: 24px; height: 24px; place-items: center; padding: 0; }
.border-selector-fields { display: grid; grid-template-columns: auto minmax(0, 1fr); gap: 8px; align-items: start; }
.border-selector-fields :deep(.ant-form-item) { min-width: 0; margin-bottom: 0; }
.border-selector-fields :deep(.ant-form-item-control-input) { min-height: var(--edge-control-height); }
.border-color-field :deep(.sheet-color-control) { width: 100%; height: var(--edge-control-height); }
.border-style-field :deep(.ant-select) { width: 100%; height: var(--edge-control-height); }
.border-style-name { position: absolute; width: 1px; height: 1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; }
</style>
