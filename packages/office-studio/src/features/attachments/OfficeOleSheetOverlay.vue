<script setup lang="ts">
import { computed } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { SpreadsheetSheet } from '../../domain/model'
import type { SheetDrawingRef } from '../../domain/sheet-drawings'
import type { SheetDrawingScene } from '../drawing-groups'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout'
import { sheetDrawingPaneLayouts } from '../sheet-drawings/sheet-drawing-viewport'
import { readOfficeOleOccurrence } from '../../domain/office-ole-attachment'
import { assertOfficeOleAccess } from './office-ole-commands'
import OfficeOleHost from './OfficeOleHost.vue'

const props = defineProps<{ studio: OfficeStudio; unitId: string; sheet: SpreadsheetSheet; scene: SheetDrawingScene;
  selected?: readonly SheetDrawingRef[]; geometry: SpreadsheetGeometry; viewport: GridViewport; active: boolean; disabled?: boolean }>()
const emit = defineEmits<{ focus: []; notify: [message: string] }>()
const selected = computed(() => {
  if (props.selected?.length !== 1 || props.selected[0]?.kind !== 'shape') return
  const id = props.selected[0].id, shape = props.sheet.shapes?.find(shape => shape.id === id), object = props.scene.objects.find(object => object.ref.kind === 'shape' && object.ref.id === id)
  if (!shape || !object || !readOfficeOleOccurrence(shape.metadata)) return
  const target = { unitId: props.unitId, carrierId: id }
  try { assertOfficeOleAccess(props.studio, target, 'view') } catch { return }
  const panes = sheetDrawingPaneLayouts(props.geometry, props.viewport, object.geometry)
  const pane = panes.reduce<typeof panes[number] | undefined>((best, pane) => {
    const area = (item: typeof pane) => Math.max(0, Math.min(item.bounds.x + item.bounds.width, item.clip.x + item.clip.width) - Math.max(item.bounds.x, item.clip.x))
      * Math.max(0, Math.min(item.bounds.y + item.bounds.height, item.clip.y + item.clip.height) - Math.max(item.bounds.y, item.clip.y))
    return !best || area(pane) > area(best) ? pane : best
  }, undefined)
  if (pane) return { target, position: { x: pane.bounds.x, y: pane.bounds.y } }
})
</script>

<template>
  <OfficeOleHost :studio="studio" :unit-id="unitId" :active="active" :target="selected?.target" :position="selected?.position"
    :viewport="viewport" :disabled="disabled" @focus="emit('focus')" @notify="message => emit('notify', message)" />
</template>
