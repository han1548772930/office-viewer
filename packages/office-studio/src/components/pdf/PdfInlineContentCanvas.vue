<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch, type CSSProperties } from 'vue'
import type { PdfContentObject } from '../../features/pdf/pdf-content-object-model.ts'
import type { PdfContentRecordLayout } from '../../features/pdf/pdf-native-client.ts'
import type { RenderSurface } from '../../rendering/contracts.ts'
import { createRenderSurface } from '../../rendering/createRenderSurface.ts'
import { pdfInlinePlacement } from './pdf-inline-record.ts'
import { pdfInlineContentScene } from './pdf-inline-canvas.ts'

const props = defineProps<{ object: PdfContentObject; records: readonly PdfContentRecordLayout[]; recordId?: string
  width: number; height: number; scale: number; pageRotation: number; visible: boolean; layoutCurrent: boolean }>()
const emit = defineEmits<{ ready: [objectId: string]; failed: [objectId: string, reason: unknown] }>()
const host = ref<HTMLElement>(), surface = shallowRef<RenderSurface>()
let active = true
const frame = computed(() => pdfInlinePlacement(props.object, [0, 0, 1, 1], props.width, props.height, props.pageRotation))
const placement = computed<CSSProperties>(() => ({ left: `${frame.value.left}px`, top: `${frame.value.top}px`,
  width: `${frame.value.width}px`, height: `${frame.value.height}px`, transform: `rotate(${frame.value.angle}deg)`,
  visibility: props.visible ? 'visible' : 'hidden' }))
function render(): void {
  const target = surface.value
  if (!target) return
  try {
    const { width, height } = frame.value
    target.resize(width, height)
    target.render(pdfInlineContentScene(props.records, props.recordId, width, height, props.object.direction, props.scale))
  } catch (reason) {
    surface.value = undefined
    target.dispose()
    if (active) emit('failed', props.object.id, reason)
  }
}
onMounted(async () => {
  const element = host.value
  if (!element) return
  const owner = props.object.id
  try {
    const target = await createRenderSurface(element)
    if (!active || props.object.id !== owner) { target.dispose(); return }
    surface.value = target
    render()
    if (surface.value === target) emit('ready', owner)
  } catch (reason) { if (active && props.object.id === owner) emit('failed', owner, reason) }
})
watch([frame, () => props.records, () => props.recordId, () => props.scale, () => props.object.direction], render, { flush: 'post' })
onBeforeUnmount(() => { active = false; surface.value?.dispose(); surface.value = undefined })
</script>

<template>
  <div ref="host" class="pdf-inline-content-canvas" :style="placement" aria-hidden="true"
    :data-pdf-layout-current="layoutCurrent" :data-pdf-editing-object="object.id" />
</template>

<style scoped>
.pdf-inline-content-canvas { position: absolute; transform-origin: center; pointer-events: none; overflow: hidden; }
</style>
