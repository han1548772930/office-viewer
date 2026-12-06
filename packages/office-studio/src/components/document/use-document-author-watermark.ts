import { computed, onActivated, onDeactivated, onMounted, onUnmounted, ref, watch } from 'vue'
import type { DocumentModel } from '../../domain/model'
import type { SheetWatermarkUser } from '../../domain/sheet-watermark'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import type { DocumentViewport } from '../../features/document/rendering/document-scene'
import { DocumentWatermarkPageCache, type DocumentPageWatermarkSources } from '../../features/document/watermark/document-watermark-page-cache'
import type { DocumentTextWorkerFactories } from '../../features/document/layout/document-text-preparation'

export function useDocumentAuthorWatermark(context: { owner(): unknown; model(): DocumentModel; layout(): DocumentLayout; viewport(): DocumentViewport;
  user(): SheetWatermarkUser; permission(): DocumentPermissionContext | undefined; workers?(): DocumentTextWorkerFactories | undefined }) {
  const version = ref(0), error = ref('')
  let mounted = false, active = true
  const createCache = () => new DocumentWatermarkPageCache(() => { version.value++ }, message => { error.value = message }, context.workers?.())
  let cache = createCache()
  const sync = (refreshModels: boolean) => { if (mounted && active) cache.sync(context.model(), context.layout(), context.viewport(), context.user(), context.permission(), refreshModels) }
  watch([() => context.model().watermark, () => context.model().permissionRules, context.user, context.permission], () => sync(true), { deep: true })
  watch([context.layout, context.viewport], () => sync(false))
  watch(context.owner, () => { cache.clear(); sync(true) }, { flush: 'sync' })
  watch(() => context.workers?.(), () => { cache.dispose(); cache = createCache(); sync(true) }, { flush: 'sync' })
  const sources = computed<DocumentPageWatermarkSources>(() => { version.value; return mounted && active ? cache.sources() : new Map() })
  onMounted(() => { mounted = true; sync(true) })
  onActivated(() => { active = true; sync(true) })
  onDeactivated(() => { active = false; cache.clear() })
  onUnmounted(() => { mounted = false; cache.dispose() })
  return { sources, error }
}
