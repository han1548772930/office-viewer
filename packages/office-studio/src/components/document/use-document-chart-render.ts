import { computed, onActivated, onDeactivated, onMounted, onUnmounted, ref, watch } from 'vue'
import type { DocumentModel } from '../../domain/model'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
import type { DocumentViewport } from '../../features/document/rendering/document-scene'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { documentLayoutCharts } from '../../features/document/layout/document-chart-layout'
import { DocumentChartRenderOwner } from '../../features/document/charts/document-chart-render-owner'
import { documentDrawingEffectiveProperties } from '../../features/document/shapes/document-drawing-state'
import type { ChartThemeRegistry } from '../../features/charts/chart-theme-registry'
import type { ChartRenderTheme } from '../../features/charts/chart-theme'
import type { ComputeClientOptions, OfficeComputeClient } from '../../compute/client'
import type { ChartVector } from '../../features/charts/chart-geometry'

export function useDocumentChartRender(context: { owner(): unknown; model(): DocumentModel; layout(): DocumentLayout; viewport(): DocumentViewport; permission(): DocumentPermissionContext | undefined; chartThemes?(): ChartThemeRegistry | undefined; renderTheme?(): ChartRenderTheme;
  computeFactory?(): ((options: ComputeClientOptions) => OfficeComputeClient) | undefined }) {
  const version = ref(0), error = ref(''); let mounted = false, active = true
  const createOwner = () => new DocumentChartRenderOwner(() => { version.value++ }, message => { error.value = message }, undefined, context.computeFactory?.())
  let owner = createOwner()
  const sync = () => {
    if (!mounted || !active) return
    const viewport = context.viewport(), scale = viewport.zoom / 100, pages = new Set(context.layout().pages.filter(page => page.y * scale <= viewport.scrollTop + viewport.height + 64
      && (page.y + page.height) * scale >= viewport.scrollTop - 64).map(page => page.index)), model = context.model(), properties = documentDrawingEffectiveProperties(model),
      ids = new Set(documentLayoutCharts(context.layout()).filter(chart => pages.has(chart.page) && properties.get('chart:'+chart.chart.id)?.visible !== false).map(chart => chart.chart.id))
    owner.sync(model, (model.charts ?? []).filter(chart => ids.has(chart.id)), context.permission(), context.chartThemes?.(), context.renderTheme?.()); version.value++
  }
  watch([context.model, context.layout, context.viewport, context.permission, () => context.permission()?.userId], sync, { flush: 'sync' })
  watch([context.owner, () => context.computeFactory?.()], () => { owner.dispose(); owner = createOwner(); error.value = ''; sync(); version.value++ }, { flush: 'sync' })
  watch([() => context.chartThemes?.(), () => context.chartThemes?.()?.revision.value ?? 0, () => context.renderTheme?.()], () => { owner.clear(); error.value = ''; sync() }, { flush: 'sync' })
  const sources = computed(() => { version.value; return owner.sources() })
  const invalidate = () => { owner.clear(); error.value = ''; sync(); version.value++ }
  onMounted(() => { mounted = true; sync() })
  onActivated(() => { active = true; sync() })
  onDeactivated(() => { active = false; owner.clear(); version.value++ })
  onUnmounted(() => { mounted = false; owner.dispose() })
  const contentAt = (id: string, point: ChartVector) => { version.value; return active && mounted ? owner.contentAt(id, point) : undefined }
  return { sources, error, invalidate, contentAt }
}
