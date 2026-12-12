<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { objectFrameCommands, type PdfObjectControl, type PdfObjectControls } from './pdf-object-controls.ts'
import type { PdfObjectBounds } from './pdf-content-interaction.ts'
import type { PdfVisiblePageRegion } from '../../features/pdf/pdf-page-viewport.ts'

const props = defineProps<{ controls: PdfObjectControls; dpr: number; bounds: PdfObjectBounds; angle: number; color: string; paper: string; handles: boolean; active?: PdfObjectControl; region?: PdfVisiblePageRegion }>()
const canvas = ref<HTMLCanvasElement>()
const frame = computed(() => {
  const { width, height } = props.controls
  const cmds = objectFrameCommands(props.bounds, props.angle, width, height, props.color, props.paper, 1, props.handles, props.controls, props.active)
  const points = cmds.flatMap(c => c.kind === 'polygon' ? c.points : c.kind === 'line' ? [{ x: c.x1, y: c.y1 }, { x: c.x2, y: c.y2 }] : [])
  const region = props.region ?? { x: 0, y: 0, width: 1, height: 1 }
  const left = Math.floor(Math.max(region.x * width, Math.min(...points.map(p => p.x)) - 2))
  const top = Math.floor(Math.max(region.y * height, Math.min(...points.map(p => p.y)) - 2))
  const w = Math.max(1, Math.ceil(Math.min((region.x + region.width) * width, Math.max(...points.map(p => p.x)) + 2)) - left)
  const h = Math.max(1, Math.ceil(Math.min((region.y + region.height) * height, Math.max(...points.map(p => p.y)) + 2)) - top)
  return { cmds, left, top, w, h }
})
watch([canvas, frame, () => props.dpr], ([el, f, dpr]) => {
  if (!el) return
  const scale = Math.min(dpr, 4096 / Math.max(f.w, f.h), Math.sqrt(4000000 / f.w / f.h))
  el.width = Math.max(1, Math.ceil(f.w * scale)); el.height = Math.max(1, Math.ceil(f.h * scale))
  const ctx = el.getContext('2d')
  if (!ctx) return
  ctx.scale(el.width / f.w, el.height / f.h); ctx.translate(-f.left, -f.top)
  for (const c of f.cmds) {
    ctx.beginPath()
    if (c.kind === 'line') {
      ctx.moveTo(c.x1, c.y1); ctx.lineTo(c.x2, c.y2); ctx.lineWidth = c.width ?? 1; ctx.lineCap = c.lineCap ?? 'butt'; ctx.strokeStyle = c.color; ctx.stroke()
    } else if (c.kind === 'polygon') {
      c.points.forEach((p, i) => i ? ctx.lineTo(p.x, p.y) : ctx.moveTo(p.x, p.y)); ctx.closePath(); ctx.fillStyle = c.fill; ctx.fill()
    }
  }
}, { flush: 'post' })
</script>
<template>
  <canvas ref="canvas" aria-hidden="true" class="pdf-transform-controls" :style="{ left: frame.left + 'px', top: frame.top + 'px', width: frame.w + 'px', height: frame.h + 'px' }" />
</template>
<style scoped>
.pdf-transform-controls { position: absolute; z-index: 4; pointer-events: none; }
</style>
