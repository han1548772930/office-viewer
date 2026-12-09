import { computed, onDeactivated, onMounted, onUnmounted, shallowRef, watch } from 'vue'
import type { DocumentModel } from '../../domain/model'
import type { DrawCommand } from '../../rendering/contracts'
import type { ChartVector } from '../../features/charts/chart-geometry'
import { chartContentTooltipText } from '../../features/charts/chart-content-tooltip'
import { officeEmbedClientPoint } from '../../features/embedding/office-embed-client-point'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
import { documentLayoutCharts } from '../../features/document/layout/document-chart-layout'
import { documentChartHoverPlacement } from '../../features/document/charts/document-chart-hover'
import type { DocumentChartHoverSource, DocumentChartRenderSources } from '../../features/document/charts/document-chart-render-owner'
import type { DocumentCanvasDrawing } from '../../features/document/controllers/document-drawing-canvas'

interface DocumentChartHover { id: string; key: string; source: readonly DrawCommand[]; x: number; y: number; text: string; commands: readonly DrawCommand[] }
export function useDocumentChartHover(context: {
  model(): DocumentModel; owner(): unknown; host(): unknown; layout(): DocumentLayout; viewport(): unknown;
  blocked(): boolean; sources(): DocumentChartRenderSources; root(): HTMLElement | undefined; objects(point: ChartVector): readonly DocumentCanvasDrawing[];
  contentAt(id: string, point: ChartVector): DocumentChartHoverSource | undefined
}) {
  const hover = shallowRef<DocumentChartHover>(), charts = computed(() => documentLayoutCharts(context.layout()))
  let document: Document | undefined, window: Window | null | undefined
  const clear = () => { hover.value = undefined }
  watch([context.model, context.owner, context.host, context.layout, context.viewport, context.blocked], clear, { flush: 'sync' })
  watch(context.sources, sources => { if (hover.value && sources.get(hover.value.id) !== hover.value.source) clear() }, { flush: 'sync' })
  const current = computed(() => { const value = hover.value; return !context.blocked() && value && context.sources().get(value.id) === value.source ? value : undefined })
  const overlay = computed(() => current.value?.commands.length ? { key: current.value.key, commands: current.value.commands } : undefined)
  const move = (event: PointerEvent, top: DocumentCanvasDrawing | undefined, point: ChartVector | undefined) => {
    const root = context.root()
    if (!root || context.blocked() || !point || event.buttons || event.pointerType === 'touch') { clear(); return }
    const anchor = officeEmbedClientPoint(root, event.clientX, event.clientY)
    if (anchor.x < 0 || anchor.y < 0 || anchor.x >= root.clientWidth || anchor.y >= root.clientHeight) { clear(); return }
    const placement = documentChartHoverPlacement(context.model(), context.objects(point), charts.value, top, point),
      content = placement && context.contentAt(placement.placement.chart.id, placement.point)
    if (!placement || !content || !content.content && !content.commands.length) { clear(); return }
    hover.value = { id: placement.placement.chart.id, key: placement.placement.key, source: content.source, x: anchor.x, y: anchor.y,
      text: chartContentTooltipText(content.content), commands: content.commands }
  }
  const keydown = (event: KeyboardEvent) => { if (event.key === 'Escape') clear() }
  const pointerdown = () => clear()
  const focusin = (event: FocusEvent) => { if (event.target && !context.root()?.contains(event.target as Node)) clear() }
  const visibility = () => { if (document?.visibilityState === 'hidden') clear() }
  onMounted(() => {
    document = context.root()?.ownerDocument; window = document?.defaultView
    document?.addEventListener('keydown', keydown, true); document?.addEventListener('pointerdown', pointerdown, true)
    document?.addEventListener('focusin', focusin, true); document?.addEventListener('visibilitychange', visibility)
    window?.addEventListener('blur', clear)
  })
  onDeactivated(clear)
  onUnmounted(() => {
    clear(); document?.removeEventListener('keydown', keydown, true); document?.removeEventListener('pointerdown', pointerdown, true)
    document?.removeEventListener('focusin', focusin, true); document?.removeEventListener('visibilitychange', visibility)
    window?.removeEventListener('blur', clear); document = undefined; window = undefined
  })
  return { current, overlay, clear, move }
}
