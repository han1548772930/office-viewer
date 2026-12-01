<script setup lang="ts">
import { computed, onActivated, onBeforeUnmount, onDeactivated, ref, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { SpreadsheetSheet } from '../../domain/model'
import type { SheetDrawingRef } from '../../domain/sheet-drawings'
import type { SheetDrawingScene } from '../../features/drawing-groups/index'
import { SheetEmbeddingAnchorCache, sheetEmbeddingLayouts } from '../../features/sheet-workbench/sheet-embedding-layout'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout'
import SpreadsheetEmbeddingHost from './SpreadsheetEmbeddingHost.vue'

const props = defineProps<{ studio: OfficeStudio; unitId: string; sheet: SpreadsheetSheet; scene: SheetDrawingScene;
  geometry: SpreadsheetGeometry; viewport: GridViewport; active: boolean; disabled?: boolean; userId: string; expandedShapeId?: string; selected?: readonly SheetDrawingRef[] }>()
const emit = defineEmits<{ enter: [shapeId: string]; expand: [shapeId: string]; collapse: []; 'return-focus': [];
  'host-wheel': [value: { deltaX: number; deltaY: number; deltaMode: number }]; 'host-pointer': [event: PointerEvent];
  'content-height': [shapeId: string, height: number | undefined] }>()
const mountedActive = ref(true), anchorCache = new SheetEmbeddingAnchorCache()
const enabled = computed(() => mountedActive.value && props.active && !props.studio.isDisposed)
const anchors = computed(() => anchorCache.read(props.sheet))
const layouts = computed(() => enabled.value
  ? sheetEmbeddingLayouts(props.sheet, props.scene, props.geometry, props.viewport, props.userId, anchors.value, props.expandedShapeId) : [])
watch(layouts, current => {
  if (props.expandedShapeId && !current.some(layout => layout.shapeId === props.expandedShapeId)) emit('collapse')
}, { flush: 'post' })
watch(() => props.unitId, () => anchorCache.clear(), { flush: 'sync' })
onActivated(() => { mountedActive.value = true })
onDeactivated(() => { mountedActive.value = false })
onBeforeUnmount(() => anchorCache.clear())
</script>

<template>
  <div class="sheet-embedding-overlay">
    <SpreadsheetEmbeddingHost v-for="layout in layouts" :key="layout.key" :studio="studio" :unit-id="unitId"
      :layout="layout" :active="enabled" :disabled="disabled" :expanded="layout.shapeId === expandedShapeId"
      :selected="selected?.some(ref => ref.kind === 'shape' && ref.id === layout.shapeId)" @enter="id => emit('enter', id)"
      @expand="id => emit('expand', id)" @collapse="emit('collapse')" @return-focus="emit('return-focus')" @host-wheel="value => emit('host-wheel', value)"
      @host-pointer="event => emit('host-pointer', event)" @content-height="(shapeId, height) => emit('content-height', shapeId, height)" />
  </div>
</template>

<style scoped>
.sheet-embedding-overlay { position: absolute; inset: 0; z-index: 3; pointer-events: none; }
</style>
