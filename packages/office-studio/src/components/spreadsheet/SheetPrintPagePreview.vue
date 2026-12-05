<script setup lang="ts">
import { computed, onMounted, onUnmounted, ref, watch } from 'vue'
import { Alert, theme } from 'antdv-next'
import type { RenderSurface } from '../../rendering/contracts.ts'
import { createRenderSurface } from '../../rendering/createRenderSurface.ts'
import type { SheetPrintPage } from '../../features/sheet-print/sheet-print-layout.ts'
import type { PreparedSheetPrint } from '../../features/sheet-print/sheet-print-preparation.ts'
import { createSheetPrintPageScene, type SheetPrintPageScene } from '../../features/sheet-print/sheet-print-scene.ts'
const props = defineProps<{ prepared: PreparedSheetPrint; page: SheetPrintPage; zoom: number }>()
const { token } = theme.useToken()
const host = ref<HTMLElement>(), error = ref(''), frameStyle = computed(() => ({ width: `${props.page.size.w * props.zoom}px`, height: `${props.page.size.h * props.zoom}px` })),
  hostStyle = computed(() => ({ width: `${props.page.size.w}px`, height: `${props.page.size.h}px`, transform: `scale(${props.zoom})` }))
let surface: RenderSurface | undefined, product: SheetPrintPageScene | undefined, disposed = false, generation = 0
async function render(): Promise<void> {
  if (!surface || disposed) return
  const owner = ++generation, prepared = props.prepared, page = props.page
  let next: SheetPrintPageScene | undefined
  try {
    const conditionalFormatFormulas = await prepared.prepareConditionalPage?.(page)
    if (disposed || owner !== generation || prepared !== props.prepared || page !== props.page) return
    next = createSheetPrintPageScene(prepared, page, { conditionalFormatFormulas })
    surface.resize(props.page.size.w, props.page.size.h); surface.render(next.scene)
    product?.dispose(); product = next; error.value = ''
  } catch (reason) { next?.dispose(); if (!disposed && owner === generation) error.value = reason instanceof Error ? reason.message : '无法绘制打印页面。' }
}
watch([() => props.prepared, () => props.page], render, { flush: 'post' })
onMounted(async () => {
  if (!host.value) return
  try { const created = await createRenderSurface(host.value); if (disposed) { created.dispose(); return }; surface = created; render() }
  catch (reason) { if (!disposed) error.value = reason instanceof Error ? reason.message : '无法建立打印预览画布。' }
})
onUnmounted(() => { disposed = true; surface?.dispose(); product?.dispose() })
</script>
<template>
  <div class="print-page-frame" :style="frameStyle" role="img" :aria-label="`${page.sheetName} 第${page.sheetNumber}页打印预览`"><div ref="host" class="print-page-canvas" :style="hostStyle" /></div>
  <Alert v-if="error" type="error" :title="error" show-icon />
</template>
<style scoped>
/* White is the printed paper content, independent of the workbench theme. */
.print-page-frame { position: relative; flex: none; margin: 20px auto; box-shadow: v-bind('token.boxShadow'); background: #fff; overflow: hidden; }
.print-page-canvas { position: relative; transform-origin: top left; }
</style>
