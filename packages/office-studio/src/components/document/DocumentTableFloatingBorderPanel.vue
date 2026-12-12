<script setup lang="ts">
import { computed, ref } from 'vue'
import { Button, ConfigProvider, Divider, InputNumber, Select, Tooltip } from 'antdv-next'
import { Palette } from 'lucide-vue-next'
import type { DocumentTableActionState } from '../../features/document/commands/table-commands'
import type { DocumentTableCommand } from '../../features/document/commands/table-command-types'
import type { DocumentTableCellRange } from '../../features/document/model/document-table-grid'
import { DOCUMENT_TABLE_DEFAULT_BORDER, type DocumentTableBorderPreset } from '../../features/document/model/document-table-style'
import { DOCUMENT_TABLE_BORDER_LABELS } from './document-table-ribbon'
import DocumentTableColorControl from './DocumentTableColorControl.vue'

type Border = NonNullable<Extract<DocumentTableCommand, { id: 'doc.command.table-set-border' }>['border']>
type Field = 'color' | 'width' | 'style'
const props = defineProps<{ id: string; tableId: string; range: DocumentTableCellRange; border?: Border;
  commandState: (command: DocumentTableCommand) => DocumentTableActionState; mobile?: boolean }>()
const emit = defineEmits<{ command: [command: DocumentTableCommand, close: boolean] }>()
const root = ref<HTMLElement>()
const openField = ref<Field>()
const widthOptions = [0, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map(value => ({ value, label: `${value} pt` }))
const lineStyles = [{ value: 'solid', label: '实线' }, { value: 'dot', label: '点线' }, { value: 'dash', label: '虚线' }] as const
const sides = ['top', 'right', 'bottom', 'left', 'horizontal', 'vertical'] as const
const presetSides: Record<DocumentTableBorderPreset, readonly (typeof sides[number])[]> = {
  all: sides, inner: ['horizontal', 'vertical'], outer: ['top', 'right', 'bottom', 'left'],
  top: ['top'], bottom: ['bottom'], left: ['left'], right: ['right'], innerHorizontal: ['horizontal'], innerVertical: ['vertical'], none: [],
}
const presets = Object.keys(presetSides) as DocumentTableBorderPreset[]
const target = computed(() => ({ tableId: props.tableId, range: props.range }))
const border = computed(() => props.border ?? DOCUMENT_TABLE_DEFAULT_BORDER)
const presetCommand = (preset: DocumentTableBorderPreset): DocumentTableCommand => ({ id: 'doc.command.table-set-border', ...target.value, preset, replacePreset: true })
const colorCommand = (color: string | null): DocumentTableCommand => ({ id: 'doc.command.table-set-border-color', ...target.value, color })
const widthCommand = (points: number): DocumentTableCommand => ({ id: 'doc.command.table-set-border-width', ...target.value, width: points * 4 / 3 })
const styleCommand = (style: Border['style']): DocumentTableCommand => ({ id: 'doc.command.table-set-border-style', ...target.value, style })
function setOpenField(field: Field, open: boolean) {
  if (open) openField.value = field
  else if (openField.value === field) openField.value = undefined
}
function popupContainer(trigger?: HTMLElement): HTMLElement {
  return root.value ?? trigger?.ownerDocument.body ?? document.body
}
function apply(command: DocumentTableCommand, close = false) {
  if (!props.commandState(command).available) return
  openField.value = undefined
  emit('command', command, close)
}
function onEscape(event: KeyboardEvent) {
  if (!openField.value || event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  event.preventDefault()
  event.stopPropagation()
  const field = openField.value
  openField.value = undefined
  root.value?.querySelector<HTMLElement>(`[data-border-field="${field}"] :is(input, button)`)?.focus({ preventScroll: true })
}
</script>

<template>
  <section :id="id" ref="root" class="document-table-border-panel" :class="{ 'is-mobile': mobile }" role="group" aria-label="表格边框" @pointerdown.stop @keydown.esc="onEscape">
    <div class="document-table-border-presets">
      <Tooltip v-for="preset in presets" :key="preset" :title="DOCUMENT_TABLE_BORDER_LABELS[preset]" placement="bottom">
        <Button type="text" size="small" :aria-label="DOCUMENT_TABLE_BORDER_LABELS[preset]" :disabled="!commandState(presetCommand(preset)).available"
          @click="apply(presetCommand(preset), true)">
          <span class="document-table-border-glyph" aria-hidden="true">
            <i v-for="side in sides" :key="side" :class="[side, { 'is-active': presetSides[preset].includes(side) }]" />
          </span>
        </Button>
      </Tooltip>
    </div>
    <Divider class="document-table-border-divider" />
    <ConfigProvider :get-popup-container="popupContainer">
      <div class="document-table-border-fields">
        <div v-if="!mobile" data-border-field="color">
          <DocumentTableColorControl title="边框颜色" field="border" :icon="Palette" :default-color="DOCUMENT_TABLE_DEFAULT_BORDER.color"
            :last-color="border.color" :selected-color="border.color" :table-id="tableId" :range="range" :disabled="!commandState(colorCommand(border.color)).available"
            :open="openField === 'color'" @update:open="value => setOpenField('color', value)" @insert="params => apply(colorCommand(params.color))" />
        </div>
        <div data-border-field="width">
          <InputNumber v-if="mobile" size="small" aria-label="边框宽度" :min="0" :max="20" :controls="false"
            :value="Number((border.width * 0.75).toPrecision(12))" :disabled="!commandState(widthCommand(border.width * 0.75)).available"
            @change="value => { if (typeof value === 'number' && Number.isFinite(value) && value >= 0 && value <= 20) apply(widthCommand(value)) }" />
          <Select v-else size="small" aria-label="边框宽度" :value="Number((border.width * 0.75).toPrecision(12))" :options="widthOptions.map(option => ({ ...option,
            disabled: !commandState(widthCommand(option.value)).available }))" :disabled="!commandState(widthCommand(border.width * 0.75)).available"
            :open="openField === 'width'" @open-change="value => setOpenField('width', value)" @change="value => { if (typeof value === 'number') apply(widthCommand(value)) }" />
        </div>
        <div data-border-field="style">
          <Select size="small" aria-label="边框样式" :value="border.style" :options="lineStyles.map(option => ({ ...option,
            disabled: !commandState(styleCommand(option.value)).available }))" :disabled="!commandState(styleCommand(border.style)).available"
            :open="openField === 'style'" @open-change="value => setOpenField('style', value)" @change="value => { const option = lineStyles.find(item => item.value === value); if (option) apply(styleCommand(option.value)) }" />
        </div>
      </div>
    </ConfigProvider>
  </section>
</template>

<style scoped>
.document-table-border-panel { position: relative; display: grid; gap: 6px; }
.document-table-border-presets { display: grid; grid-template-columns: repeat(5, minmax(26px, 1fr)); gap: 3px; }
.document-table-border-presets :deep(.ant-btn) { padding-inline: 4px; }
.document-table-border-fields { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
.document-table-border-fields :deep(.ant-select) { min-width: 68px; }
.document-table-border-panel.is-mobile .document-table-border-fields { order: -1; display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); }
.document-table-border-panel.is-mobile .document-table-border-presets { order: 1; }
.document-table-border-panel.is-mobile :deep(:is(.ant-select, .ant-input-number)) { width: 100%; }
.document-table-border-divider { margin: 2px 0; }
.document-table-border-glyph { width: 15px; height: 15px; position: relative; color: inherit; display: inline-block; }
.document-table-border-glyph i { position: absolute; opacity: .28; }
.document-table-border-glyph .is-active { opacity: 1; }
.document-table-border-glyph :is(.top, .horizontal, .bottom) { width: 100%; height: 1px; inset-inline-start: 0; background: currentColor; }
.document-table-border-glyph :is(.left, .vertical, .right) { width: 1px; height: 100%; top: 0; background: currentColor; }
.document-table-border-glyph .top { top: 0; }
.document-table-border-glyph .bottom { bottom: 0; }
.document-table-border-glyph .horizontal { top: 7px; }
.document-table-border-glyph .left { left: 0; }
.document-table-border-glyph .right { right: 0; }
.document-table-border-glyph .vertical { left: 7px; }
</style>
