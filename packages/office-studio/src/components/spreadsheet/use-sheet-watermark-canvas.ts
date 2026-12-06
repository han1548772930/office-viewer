import { computed, onActivated, onDeactivated, onMounted, onUnmounted, ref, watch } from 'vue'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../domain/sheet-watermark.ts'
import { SheetWatermarkRenderCache } from '../../features/sheet-watermark/sheet-watermark-raster.ts'
import type { DocumentTextWorkerFactories } from '../../features/document/layout/document-text-preparation'

export function useSheetWatermarkCanvas(context: { model(): SheetWatermarkModel | null | undefined; user(): SheetWatermarkUser; size(): { width: number; height: number }; workers?(): DocumentTextWorkerFactories | undefined }) {
  const version = ref(0), error = ref('')
  let mounted = false, active = true
  const createCache = () => new SheetWatermarkRenderCache(() => { version.value++ }, message => { error.value = message }, context.workers?.())
  let cache = createCache()
  const sync = () => { if (mounted && active) { error.value = ''; cache.sync(context.model(), context.user()) } }
  watch([context.model, context.user], sync, { deep: true })
  watch(() => context.workers?.(), () => { cache.dispose(); cache = createCache(); sync(); version.value++ }, { flush: 'sync' })
  const sceneOptions = computed(() => {
    version.value
    const size = context.size(), source = mounted && active && size.width > 0 && size.height > 0 ? cache.source(size.width, size.height) : undefined
    return { watermarkImageSource: source, watermarkImageVersion: cache.version }
  })
  onMounted(() => { mounted = true; sync() })
  onActivated(() => { active = true; sync() })
  onDeactivated(() => { active = false; cache.clear(); version.value++ })
  onUnmounted(() => { mounted = false; cache.dispose() })
  return { sceneOptions, error, capture: (width: number, height: number, pixelRatio = 1) => mounted && active ? cache.capture(width, height, pixelRatio) : undefined }
}
