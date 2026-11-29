<script setup lang="ts">
import { onMounted, onUnmounted, ref, watch } from 'vue'
import type { SheetShapeCatalogEntry } from '../../features/sheet-shapes/sheet-shape-catalog.ts'
import { sheetShapeDefaultData } from '../../features/sheet-shapes/sheet-shape-catalog.ts'
import { renderSheetShapeRaster } from '../../features/sheet-shapes/sheet-shape-renderer.ts'
const props = defineProps<{ entry: SheetShapeCatalogEntry }>()
const canvas = ref<HTMLCanvasElement>(), error = ref('')
let mounted = false
function draw() {
  if (!mounted || !canvas.value) return
  try {
    const result = renderSheetShapeRaster({ id: 'picker-preview', source: { kind: 'preset', preset: props.entry.preset }, geometry: { width: 34, height: props.entry.group === 'line' ? 20 : 28, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }, shapeData: sheetShapeDefaultData(props.entry) }, { dpr: 1, maxWorkingBytes: 128 * 1024, hostOffset: { x: 0, y: 0 } })
    try { const target = canvas.value.getContext('2d'); if (!target) return; target.clearRect(0, 0, 48, 40); target.drawImage(result.canvas, 0, 0, 48, 40); error.value = '' }
    finally { result.dispose() }
  } catch (reason) { error.value = reason instanceof Error ? reason.message : '形状预览失败。' }
}
watch(() => props.entry, draw)
onMounted(() => { mounted = true; draw() })
onUnmounted(() => { mounted = false; if (canvas.value) canvas.value.width = canvas.value.height = 1 })
</script>
<template><canvas ref="canvas" width="48" height="40" :title="error || entry.label" aria-hidden="true" /></template>
