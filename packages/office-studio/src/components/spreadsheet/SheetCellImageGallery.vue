<script setup lang="ts">
import { onMounted, onUnmounted, ref } from 'vue'
import { Button, Modal, theme } from 'antdv-next'
import { X, ZoomIn, ZoomOut, SquareEqual } from 'lucide-vue-next'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { sheetGalleryZoom } from '../../rendering/spreadsheet/cell-image-hit.ts'
import SheetImagePreview from './SheetImagePreview.vue'

defineProps<{ resource: SheetImageResource; source: HTMLImageElement }>()
const emit = defineEmits<{ close: [] }>()
const zoom = ref(1), { token } = theme.useToken(), closeButton = ref<{ focus(): void }>()
const size = ref({ width: window.innerWidth, height: window.innerHeight })
function resize() { size.value = { width: window.innerWidth, height: window.innerHeight } }
function wheel(event: WheelEvent) {
  event.preventDefault(); event.stopPropagation()
  zoom.value = sheetGalleryZoom(zoom.value, event.deltaY)
}
onMounted(() => {
  window.addEventListener('wheel', wheel, { passive: false, capture: true })
  window.addEventListener('resize', resize)
})
onUnmounted(() => { window.removeEventListener('wheel', wheel, true); window.removeEventListener('resize', resize) })
</script>
<template>
  <Modal open :z-index="1080" :footer="null" :closable="false" :focus-trigger-after-close="false" :width="'100vw'"
    :style="{ top: 0, padding: 0, maxWidth: '100vw', margin: 0 }" aria-label="图片预览" :styles="{ container: { padding: 0, background: 'transparent' } }"
    @cancel="emit('close')" @after-open-change="(open: boolean) => open && closeButton?.focus()">
    <div class="sheet-gallery" :style="{ background: token.colorBgMask }" @click.self="emit('close')" @pointerdown.stop @dblclick.stop>
      <Button ref="closeButton" class="gallery-close" size="large" shape="circle" aria-label="关闭图片预览" @click="emit('close')"><X :size="18" /></Button>
      <div class="gallery-frame" :style="{ transform: `scale(${zoom})` }">
        <SheetImagePreview :resource="resource" :borrowed-source="source" :gallery="size" />
      </div>
      <div role="toolbar" aria-label="图片缩放" class="gallery-tools" :style="{ background: token.colorBgElevated }">
        <Button type="text" shape="circle" aria-label="放大" :disabled="zoom >= 2" @click="zoom = sheetGalleryZoom(zoom, 'in')"><ZoomIn :size="18" /></Button>
        <Button type="text" shape="circle" aria-label="缩小" :disabled="zoom <= 0.5" @click="zoom = sheetGalleryZoom(zoom, 'out')"><ZoomOut :size="18" /></Button>
        <Button type="text" shape="circle" aria-label="还原缩放" :disabled="zoom === 1" @click="zoom = 1"><SquareEqual :size="18" /></Button>
      </div>
    </div>
  </Modal>
</template>
<style scoped>
.sheet-gallery { display: flex; align-items: center; justify-content: center; height: 100dvh; overflow: hidden; position: relative; user-select: none; }
.gallery-close { position: absolute; inset-inline-end: 16px; top: 16px; z-index: 1; }
.gallery-frame { transition: transform 300ms ease-out; }
.gallery-tools { position: absolute; bottom: 24px; display: flex; gap: 12px; padding: 12px 24px; border-radius: 999px; }
@media (prefers-reduced-motion: reduce) { .gallery-frame { transition: none; } }
</style>
