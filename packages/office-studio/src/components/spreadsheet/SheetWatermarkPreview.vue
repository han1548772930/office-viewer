<script setup lang="ts">
import { computed, onMounted, onUnmounted, ref, watch } from 'vue'
import { Alert, theme } from 'antdv-next'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../domain/sheet-watermark.ts'
import type { RenderSurface } from '../../rendering/contracts.ts'
import { createRenderSurface } from '../../rendering/createRenderSurface.ts'
import { useSheetWatermarkCanvas } from './use-sheet-watermark-canvas.ts'
const props = defineProps<{ watermark?: SheetWatermarkModel; userId: string; user?: SheetWatermarkUser }>()
const host = ref<HTMLElement>(), width = ref(480), error = ref(''), { token } = theme.useToken()
let surface: RenderSurface | undefined, observer: ResizeObserver | undefined, disposed = false
const watermark = useSheetWatermarkCanvas({ model: () => props.watermark, user: () => ({ name: props.userId, uid: props.userId, ...props.user }), size: () => ({ width: width.value, height: 160 }) })
const scene = computed(() => ({ width: width.value, height: 160, background: token.value.colorBgContainer,
  commands: watermark.sceneOptions.value.watermarkImageSource ? [{ kind: 'image' as const, x: 0, y: 0, width: width.value, height: 160,
    source: watermark.sceneOptions.value.watermarkImageSource, sourceVersion: watermark.sceneOptions.value.watermarkImageVersion }] : [] }))
function render(): void { if (surface && !disposed) { surface.resize(width.value, 160); surface.render(scene.value) } }
watch(scene, render, { flush: 'post' })
onMounted(async () => {
  if (!host.value) return
  try {
    const created = await createRenderSurface(host.value)
    if (disposed) { created.dispose(); return }
    surface = created
    const resize = () => { if (host.value) { width.value = Math.max(1, host.value.clientWidth); render() } }
    observer = new ResizeObserver(resize); observer.observe(host.value); resize()
  } catch (reason: unknown) { if (!disposed) error.value = reason instanceof Error ? reason.message : '无法显示水印预览。' }
})
onUnmounted(() => { disposed = true; observer?.disconnect(); surface?.dispose() })
</script>
<template>
  <div ref="host" class="watermark-preview" role="img" aria-label="水印实际绘制预览" />
  <Alert v-if="error || watermark.error.value" type="error" :title="error || watermark.error.value" show-icon />
</template>
<style scoped>
.watermark-preview { position: relative; height: 160px; overflow: hidden; border: 1px solid v-bind('token.colorBorderSecondary'); border-radius: v-bind('`${token.borderRadius}px`'); }
</style>
