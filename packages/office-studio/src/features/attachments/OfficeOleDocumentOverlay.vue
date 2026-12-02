<script setup lang="ts">
import { computed } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { DocumentModel } from '../../domain/model'
import type { DocumentLayout } from '../document/layout/document-layout'
import { documentImageFrameCorners, type DocumentImageFrame } from '../document/layout/document-image-layout'
import { sceneOffset, type DocumentViewport } from '../document/rendering/document-scene'
import { officeOleCarriers } from './office-ole-carriers'
import { assertOfficeOleAccess } from './office-ole-commands'
import OfficeOleHost from './OfficeOleHost.vue'

const props = defineProps<{ studio: OfficeStudio; model: DocumentModel; layout: DocumentLayout; viewport: DocumentViewport;
  imageIds: readonly string[]; rectangle?: DocumentImageFrame; active: boolean; disabled?: boolean; gesture?: boolean }>()
const emit = defineEmits<{ focus: []; notify: [message: string] }>()
const selected = computed(() => {
  if (!props.model.id || props.imageIds.length !== 1 || !props.rectangle || props.gesture) return
  const carrier = officeOleCarriers(props.model).find(carrier => carrier.kind === 'document' && carrier.imageId === props.imageIds[0])
  if (!carrier) return
  const target = { unitId: props.model.id, carrierId: carrier.id }
  try { assertOfficeOleAccess(props.studio, target, 'view') } catch { return }
  const offset = sceneOffset(props.layout, props.viewport), scale = props.viewport.zoom / 100,
    points = documentImageFrameCorners(props.rectangle).map(point => ({ x: offset.x + point.x * scale, y: offset.y + point.y * scale }))
  const left = Math.min(...points.map(point => point.x)), right = Math.max(...points.map(point => point.x)),
    top = Math.min(...points.map(point => point.y)), bottom = Math.max(...points.map(point => point.y))
  if (right <= 0 || left >= props.viewport.width || bottom <= 0 || top >= props.viewport.height) return
  return { target, position: { x: left, y: top } }
})
</script>

<template>
  <OfficeOleHost v-if="model.id" :studio="studio" :unit-id="model.id" :active="active" :target="selected?.target" :position="selected?.position"
    :viewport="viewport" :disabled="disabled" @focus="emit('focus')" @notify="message => emit('notify', message)" />
</template>
