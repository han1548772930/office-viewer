import type { RenderScene } from '../../../rendering/contracts'
import { interactionTint } from '../../../rendering/interaction-colors'
import { contentControlFragmentVisibleRect, hitTestDocumentContentControlFragment, type DocumentContentControlGeometry, type DocumentContentControlHighlightTarget } from '../layout/content-control-geometry'
import type { DocumentLayout } from '../layout/document-layout-types'
import { contentControlDisplayColor } from '../services/content-control-presentation'
import { sceneOffset, type DocumentViewport } from './document-scene'

export function documentContentControlHoverTarget(geometries: readonly DocumentContentControlGeometry[], point: { x: number; y: number },
  pageScoped: boolean): DocumentContentControlHighlightTarget | undefined {
  const hit = hitTestDocumentContentControlFragment(geometries, point.x, point.y)
  return hit && { controlId: hit.geometry.control.id, ...(pageScoped ? { page: hit.fragment.page } : {}) }
}

export function appendDocumentContentControlScene(scene: RenderScene, geometries: readonly DocumentContentControlGeometry[],
  layout: DocumentLayout, viewport: DocumentViewport, options: {
    selected?: DocumentContentControlHighlightTarget; hovered?: DocumentContentControlHighlightTarget; primary: string
  }): void {
  const target = options.selected ?? options.hovered
  if (!target) return
  const geometry = geometries.find(geometry => geometry.control.id === target.controlId)
  // Hidden is an appearance, not a hit-test filter; a selected hidden control still takes priority.
  if (!geometry || geometry.control.appearance === 'hidden') return
  const { control } = geometry, selected = !!options.selected
  const base = contentControlDisplayColor(control, options.primary)
  const color = interactionTint(base, selected ? 0.85 : 0.48), fill = interactionTint(base, selected ? 0.06 : 0.035)
  const scale = viewport.zoom / 100, offset = sceneOffset(layout, viewport)
  const rect = (source: { x: number; y: number; width: number; height: number }) => ({ x: offset.x + source.x * scale,
    y: offset.y + source.y * scale, width: source.width * scale, height: source.height * scale })
  for (const fragment of geometry.fragments) {
    if (target.page !== undefined && fragment.page !== target.page) continue
    const visible = contentControlFragmentVisibleRect(fragment)
    if (!visible) continue
    const area = rect(visible)
    if (area.x + area.width < 0 || area.y + area.height < 0 || area.x > viewport.width || area.y > viewport.height) continue
    const bounds = rect(fragment), clip = fragment.clip ? rect(fragment.clip) : undefined
    // These editor strokes snap in the renderer, without moving the viewport bounds or clip.
    if (control.appearance === 'tags') {
      for (const edge of [{ enabled: fragment.first, x: bounds.x, direction: 1 }, { enabled: fragment.last, x: bounds.x + bounds.width, direction: -1 }]) {
        if (!edge.enabled) continue
        scene.commands.push({ kind: 'line', x1: edge.x, x2: edge.x, y1: bounds.y, y2: bounds.y + bounds.height, color, width: 1, pixelSnap: true, clip })
        for (const y of [bounds.y, bounds.y + bounds.height]) scene.commands.push({ kind: 'line', x1: edge.x,
          x2: edge.x + 4 * edge.direction * scale, y1: y, y2: y, color, width: 1, pixelSnap: true, clip })
      }
    } else scene.commands.push({ kind: 'rect', ...bounds, fill, stroke: color, strokeWidth: 1, pixelSnap: true, clip })
  }
}
