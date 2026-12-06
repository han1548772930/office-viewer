import { computed, onActivated, onDeactivated, onMounted, onUnmounted, ref, watch } from 'vue'
import type { DocumentModel } from '../../domain/model'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
import type { DocumentViewport } from '../../features/document/rendering/document-scene'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { DocumentShapeRasterOwner, type DocumentShapeRasterSyncOptions } from '../../features/document/shapes/document-shape-raster'

export function useDocumentShapeRaster(context: { owner(): unknown; model(): DocumentModel; layout(): DocumentLayout; viewport(): DocumentViewport; permission(): DocumentPermissionContext | undefined;
  computeFactory?(): DocumentShapeRasterSyncOptions['computeClientFactory'] }) {
  const version = ref(0), error = ref(''); let mounted = false, active = true
  const owner = new DocumentShapeRasterOwner(() => { sync(); version.value++ }, message => { error.value = message })
  const sync = () => { if (mounted && active) { owner.sync(context.model(), context.layout(), context.viewport(), context.permission(), { computeClientFactory: context.computeFactory?.() }); version.value++ } }
  watch([context.model, context.layout, context.viewport, context.permission], sync)
  watch([context.owner, () => context.computeFactory?.()], () => { owner.clear(); error.value = ''; sync() }, { flush: 'sync' })
  const sources = computed(() => { version.value; return new Map(owner.sources()) })
  const invalidate = () => { owner.clear(); error.value = ''; sync(); version.value++ }
  onMounted(() => { mounted = true; sync() })
  onActivated(() => { active = true; sync() })
  onDeactivated(() => { active = false; owner.clear(); version.value++ })
  onUnmounted(() => { mounted = false; owner.dispose() })
  return { sources, error, invalidate }
}
