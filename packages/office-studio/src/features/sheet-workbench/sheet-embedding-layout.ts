import type { SpreadsheetSheet } from '../../domain/model'
import { readOfficeEmbeddedSheetDrawing, type OfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import type { SheetDrawingAffineGeometry } from '../../domain/sheet-drawings'
import { multiplyDrawingAffine, normalizeDrawingAffineGeometry } from '../../domain/drawing-affine'
import { drawingPaintOrder, drawingRefKey, drawingGroupFrame, type SheetDrawingScene } from '../drawing-groups/index'
import { effectiveSheetDrawingProperties } from '../sheet-drawings/sheet-drawing-properties'
import { sheetDrawingGeometryRange, sheetDrawingPaneLayouts } from '../sheet-drawings/sheet-drawing-viewport'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection'
import { intersectRect } from '../../rendering/geometry'
import { clipRenderTexturePolygon, renderRectPoints } from '../../rendering/affine-command-geometry'
import type { RenderRect } from '../../rendering/contracts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout'
import { sheetEmbeddingHostPolicy, type SheetEmbeddingHostPolicy } from './sheet-embedding-host-policy'

export interface SheetEmbeddingPaneLayout {
  key: string
  clip: RenderRect
  frame: SheetDrawingAffineGeometry
  frozenX: boolean
  frozenY: boolean
}
export interface SheetEmbeddingLayout {
  key: string
  shapeId: string
  anchor: OfficeEmbeddedAnchor
  worldFrame: SheetDrawingAffineGeometry
  panes: SheetEmbeddingPaneLayout[]
  order: number
  selectable: boolean
  policy: SheetEmbeddingHostPolicy
}

/** Called when author shapes change, separately from scroll/zoom projection.
 * Equal portable authors keep their validated snapshot identity and lease. */
export class SheetEmbeddingAnchorCache {
  private readonly values = new Map<string, { signature: string; anchor: OfficeEmbeddedAnchor }>()
  read(sheet: SpreadsheetSheet): ReadonlyMap<string, OfficeEmbeddedAnchor> {
    const result = new Map<string, OfficeEmbeddedAnchor>()
    for (const shape of sheet.shapes ?? []) {
      const candidate = readOfficeEmbeddedSheetDrawing(shape.metadata)
      if (!candidate) continue
      const signature = JSON.stringify(candidate), previous = this.values.get(shape.id)
      const anchor = previous?.signature === signature ? previous.anchor : candidate
      this.values.set(shape.id, { signature, anchor }); result.set(shape.id, anchor)
    }
    for (const id of this.values.keys()) if (!result.has(id)) this.values.delete(id)
    return result
  }
  clear(): void { this.values.clear() }
}

/** Use the drawing owner's current world frame, including anchor projection,
 * groups and hidden axes. Domain visibility and protected ranges precede IO. */
export function sheetEmbeddingLayouts(sheet: SpreadsheetSheet, scene: SheetDrawingScene,
  geometry: SpreadsheetGeometry, viewport: GridViewport, userId: string,
  anchors: ReadonlyMap<string, OfficeEmbeddedAnchor>, expandedShapeId?: string): SheetEmbeddingLayout[] {
  if (scene.sheetId !== sheet.id || !canViewWorksheetProtection(sheet, userId)
    || !Number.isFinite(viewport.zoom) || viewport.zoom <= 0 || viewport.width <= 0 || viewport.height <= 0) return []
  const order = drawingPaintOrder(scene), objects = new Map(scene.objects.map(object => [drawingRefKey(object.ref), object]))
  return order.flatMap((ref, index) => {
    if (ref.kind !== 'shape') return []
    const anchor = anchors.get(ref.id), object = objects.get(drawingRefKey(ref)), shape = sheet.shapes?.find(shape => shape.id === ref.id)
    if (!anchor || !object || !shape || object.available === false) return []
    const properties = effectiveSheetDrawingProperties(scene, ref)
    if (properties.visible === false || !canViewProtectedRanges(sheet, [sheetDrawingGeometryRange(geometry, object.geometry)], userId)) return []
    const panes = sheetDrawingPaneLayouts(geometry, viewport, object.geometry).flatMap(pane => {
      const clip = intersectRect(pane.bounds, pane.clip)
      if (!clip.width || !clip.height) return []
      return [{ key: `${pane.frozenX ? 'frozen' : 'scroll'}-x:${pane.frozenY ? 'frozen' : 'scroll'}-y`,
        clip, frame: pane.frame, frozenX: pane.frozenX, frozenY: pane.frozenY }]
    })
    if (!panes.length) {
      if (ref.id !== expandedShapeId) return []
      // The enlarged runtime remains leased while its author frame scrolls
      // outside the grid. Visibility/permission checks above still apply.
      panes.push({ key: 'expanded-offscreen', clip: { x: 0, y: 0, width: 0, height: 0 }, frozenX: false, frozenY: false,
        frame: { ...object.geometry, matrix: multiplyDrawingAffine({ a: viewport.zoom, b: 0, c: 0, d: viewport.zoom,
          e: geometry.headerWidth - viewport.scrollLeft, f: geometry.headerHeight - viewport.scrollTop }, object.geometry.matrix) } })
    }
    return [{ key: JSON.stringify([sheet.id, ref.id, anchor.embeddingId, anchor.childId]), shapeId: ref.id,
      anchor, worldFrame: object.geometry, panes, order: index, selectable: properties.selectable !== false, policy: sheetEmbeddingHostPolicy(shape)! }]
  })
}

/** Automatic content height is a layout result. It does not write the host's
 * author data or add child edits to host history. Movement uses the same basis. */
export function sheetEmbeddingSceneWithContentHeights(sheet: SpreadsheetSheet, scene: SheetDrawingScene,
  heights: ReadonlyMap<string, number>): SheetDrawingScene {
  if (!heights.size) return scene
  let changed = false
  const objects = scene.objects.map(object => {
    if (object.ref.kind !== 'shape') return object
    const height = heights.get(object.ref.id), shape = sheet.shapes?.find(shape => shape.id === object.ref.id)
    if (!shape || sheetEmbeddingHostPolicy(shape)?.resizeBehavior !== 'height-auto'
      || height === undefined || !Number.isFinite(height) || height <= 0 || Math.abs(height - object.geometry.height) < 0.5) return object
    changed = true
    return { ...object, geometry: normalizeDrawingAffineGeometry({ ...object.geometry, height: Math.min(100_000, height) }) }
  })
  if (!changed) return scene
  const geometries = new Map(objects.map(object => [drawingRefKey(object.ref), object.geometry]))
  const groups = new Map(scene.state.groups.map(group => [group.id, group])), resolving = new Set<string>()
  const frame = (id: string): SheetDrawingAffineGeometry => {
    const key = `group:${id}`, cached = geometries.get(key)
    if (cached) return cached
    if (resolving.has(id)) throw new TypeError('嵌入布局中的绘图分组存在循环。')
    resolving.add(id)
    const group = groups.get(id)!, geometry = drawingGroupFrame(group.members.map(ref => ref.kind === 'group'
      ? frame(ref.id) : geometries.get(drawingRefKey(ref))!), group.frame)
    resolving.delete(id); geometries.set(key, geometry); return geometry
  }
  return { ...scene, objects, state: { ...scene.state, groups: scene.state.groups.map(group => ({ ...group, frame: frame(group.id) })) } }
}

/** Switching panes changes CSS projection of one runtime, never its key. */
export function sheetEmbeddingLivePane(panes: readonly SheetEmbeddingPaneLayout[], preferredKey?: string): SheetEmbeddingPaneLayout | undefined {
  const preferred = preferredKey && panes.find(pane => pane.key === preferredKey)
  return preferred || panes.reduce<SheetEmbeddingPaneLayout | undefined>((largest, pane) =>
    !largest || pane.clip.width * pane.clip.height > largest.clip.width * largest.clip.height ? pane : largest, undefined)
}

export const SHEET_EMBEDDING_TOOLBAR_HEIGHT = 32
export interface SheetEmbeddingToolbarPane { clip: RenderRect; frame: SheetDrawingAffineGeometry; keys: string[] }

/** The host toolbar is chrome, not author content, so pane mirrors never copy it.
 * Panes with an identical projection show the same frame pixels; their clips form
 * one rectangle in the 2x2 freeze grid. The single toolbar uses the projection that
 * shows most of its top strip, clipped by that rectangle, independent of which pane
 * holds the live runtime. A strip visible nowhere keeps the live pane projection. */
export function sheetEmbeddingToolbarPane(panes: readonly SheetEmbeddingPaneLayout[], liveKey?: string,
  height = SHEET_EMBEDDING_TOOLBAR_HEIGHT): SheetEmbeddingToolbarPane | undefined {
  const groups = new Map<string, SheetEmbeddingToolbarPane>()
  for (const pane of panes) {
    const { a, b, c, d, e, f } = pane.frame.matrix, key = [a, b, c, d, e, f].join(','), group = groups.get(key)
    if (!group) { groups.set(key, { clip: { ...pane.clip }, frame: pane.frame, keys: [pane.key] }); continue }
    const left = Math.min(group.clip.x, pane.clip.x), top = Math.min(group.clip.y, pane.clip.y)
    group.clip = { x: left, y: top, width: Math.max(group.clip.x + group.clip.width, pane.clip.x + pane.clip.width) - left,
      height: Math.max(group.clip.y + group.clip.height, pane.clip.y + pane.clip.height) - top }
    group.keys.push(pane.key)
  }
  const live = (group: SheetEmbeddingToolbarPane) => liveKey !== undefined && group.keys.includes(liveKey)
  let best: SheetEmbeddingToolbarPane | undefined, bestArea = 0
  for (const group of groups.values()) {
    // A rotated strip's bounding box can overlap a pane without a single
    // toolbar pixel inside it. Score the clipped strip itself, as Canvas does.
    const strip = renderRectPoints({ x: 0, y: 0, width: group.frame.width, height }, group.frame.matrix)
    const visible = clipRenderTexturePolygon(strip.map(point => ({ ...point, u: 0, v: 0 })), renderRectPoints(group.clip))
    const origin = visible[0]
    const area = origin ? Math.abs(visible.reduce((sum, point, index) => {
      const next = visible[(index + 1) % visible.length]!
      return sum + (point.x - origin.x) * (next.y - origin.y) - (next.x - origin.x) * (point.y - origin.y)
    }, 0)) / 2 : 0
    if (area > bestArea || area > 0 && area === bestArea && live(group) && !(best && live(best))) { best = group; bestArea = area }
  }
  return best ?? [...groups.values()].find(live) ?? groups.values().next().value
}
