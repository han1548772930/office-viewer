import { caretRect, lineForPoint } from './document-layout'
import type { DocumentPoint } from '../model/document-model'
import type { DocumentLayout, LayoutFlowLocation, LayoutRect } from './document-layout-types'
import { intersectTableRect, translateTableLine, translateTableRect } from './document-table-measurement'
import { documentTableTouchKey } from './document-table-touch-slice'
import { documentHorizontalSceneOrigin } from './document-view-scale'
import type { DocumentViewport } from '../rendering/document-scene'

export interface DocumentTableViewport extends LayoutRect {
  key: string
  tableId: string
  leading: number
  virtualWidth: number
  maxScroll: number
  scrollLeft: number
}

type Owner = Partial<LayoutFlowLocation> & { page: number }
const ownerKey = (source: Owner) => JSON.stringify([source.tableRootId, source.page, source.sectionId, source.sectionFragment, source.column])
const clamp = (offset: number, limit: number) => Number.isFinite(offset) ? Math.min(limit, Math.max(0, offset)) : 0

/** Physical windows share only their source offset. A repeat strip and the
 * following body share one track. Preserve imported geometry for printing. */
export function documentTableViewports(layout: DocumentLayout, viewport: DocumentViewport, traditional: boolean,
  offsets: ReadonlyMap<string, number>): Map<string, DocumentTableViewport> {
  const regions = new Map<string, DocumentTableViewport>()
  const scale = viewport.zoom / 100
  if (!(scale > 0 && viewport.width > 0)) return regions
  const canvasLeft = (viewport.scrollLeft - documentHorizontalSceneOrigin(layout, viewport)) / scale
  for (const fragment of layout.tableFragments ?? []) {
    if (fragment.host || fragment.depth || fragment.tableRootId !== fragment.tableId) continue
    const page = layout.pages[fragment.page]
    if (!page || page.isParityBlank || fragment.width <= page.content.width) continue
    const key = ownerKey(fragment), current = regions.get(key)
    if (current) {
      const bottom = Math.max(current.y + current.height, fragment.y + fragment.height)
      current.y = Math.min(current.y, fragment.y)
      current.height = bottom - current.y
      continue
    }
    const inset = 20 / scale
    const left = traditional ? fragment.x : canvasLeft + inset
    const width = traditional ? Math.min(fragment.width, page.content.x + page.content.width - left) : viewport.width / scale - 2 * inset
    if (width <= 0) continue
    const leading = traditional ? 0 : Math.max(0, page.content.x - left)
    const virtualWidth = leading + Math.max(width, fragment.width)
    const maxScroll = virtualWidth - width
    if (maxScroll <= 0) continue
    regions.set(key, { key: documentTableTouchKey(fragment), tableId: fragment.tableId,
      x: left, y: fragment.y, width, height: fragment.height, leading, virtualWidth, maxScroll,
      scrollLeft: clamp(offsets.get(fragment.tableId) ?? 0, maxScroll) })
  }
  return regions
}

export function documentTableWheelOffset(region: DocumentTableViewport, event: Pick<WheelEvent, 'ctrlKey' | 'metaKey' | 'shiftKey' | 'deltaX' | 'deltaY'>, scale: number) {
  if (event.ctrlKey || event.metaKey || !(scale > 0)) return
  const delta = event.shiftKey ? event.deltaX || event.deltaY : Math.abs(event.deltaX) > Math.abs(event.deltaY) ? event.deltaX : 0
  if (!delta || !Number.isFinite(delta)) return
  const next = clamp(region.scrollLeft + delta / scale, region.maxScroll)
  if (next !== region.scrollLeft) return next
}

export function documentTableRangeScroll(region: DocumentTableViewport, start: number, end: number) {
  const left = region.scrollLeft - region.leading
  if (start < left) return clamp(start + region.leading, region.maxScroll)
  if (end > left + region.width) return clamp(end + region.leading - region.width, region.maxScroll)
  return region.scrollLeft
}

/** Column indexes are inclusive. Use the physical widths after layout, including merged slots. */
export function documentTableColumnScroll(region: DocumentTableViewport, widths: readonly number[], start: number, end: number,
  fitOnly = false): number | undefined {
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end >= widths.length) return
  let left = 0, right = 0
  for (let column = 0; column <= end; column++) {
    if (column === start) left = right
    right += widths[column]!
  }
  if (fitOnly && right - left > region.width) return
  return documentTableRangeScroll(region, left, right)
}

/** Drop vanished windows on committed reflow. The widest surviving extent
 * owns the shared offset, with each physical slice applying its own clamp. */
export function reconcileDocumentTableOffsets(offsets: ReadonlyMap<string, number>, windows: Iterable<DocumentTableViewport>) {
  if (!offsets.size) return offsets
  const limits = new Map<string, number>()
  for (const region of windows) limits.set(region.tableId, Math.max(limits.get(region.tableId) ?? 0, region.maxScroll))
  const result = new Map<string, number>()
  let changed = false
  for (const [id, offset] of offsets) {
    const value = clamp(offset, limits.get(id) ?? 0)
    if (value) result.set(id, value)
    if (!value || value !== offset) changed = true
  }
  return changed ? result : offsets
}

export function documentTableScrollbar(region: DocumentTableViewport, scale: number, emphasized: boolean) {
  const width = region.width - region.leading
  if (!(scale > 0 && width > 0 && region.maxScroll > 0)) return
  const track = { x: region.x + region.leading, y: region.y + region.height + 4 / scale, width, height: 10 / scale }
  const length = Math.min(width, Math.max(32 / scale, width * region.width / region.virtualWidth))
  const travel = width - length, height = (emphasized ? 8 : 6) / scale
  return { track, travel, thumb: { x: track.x + travel * region.scrollLeft / region.maxScroll,
    y: track.y + (track.height - height) / 2, width: length, height } }
}

export function documentTableScrollbarOffset(region: DocumentTableViewport, start: number, distance: number, travel: number) {
  return travel > 0 ? clamp(start + distance * region.maxScroll / travel, region.maxScroll) : region.scrollLeft
}

/** Translate the body's published objects together. Preserve identity between
 * page indexes and flat arrays so selection and render read the same glyphs. */
export function projectDocumentTableViewports(layout: DocumentLayout, regions: ReadonlyMap<string, DocumentTableViewport>): DocumentLayout {
  if (!regions.size) return layout
  const cache = new Map<object, object>()
  function project<T extends LayoutRect & Owner & { clip?: LayoutRect }>(source: T): T {
    if (!source.tableRootId) return source
    const region = regions.get(ownerKey(source))
    if (!region) return source
    const previous = cache.get(source)
    if (previous) return previous as T
    const dx = -region.scrollLeft
    const clip = source.clip ? intersectTableRect(translateTableRect(source.clip, dx, 0), region)
      : { x: region.x, y: region.y, width: region.width, height: region.height }
    const result = 'glyphs' in source ? translateTableLine(source as unknown as DocumentLayout['lines'][number], dx, 0)
      : translateTableRect(source, dx, 0)
    result.clip = clip
    if ('glyphs' in source) {
      const code = (result as DocumentLayout['lines'][number]).codeBlock
      if (code?.gutterClip) code.gutterClip = intersectTableRect(code.gutterClip, region)
    }
    cache.set(source, result)
    return result as T
  }
  const content = <T extends Pick<DocumentLayout, 'cells' | 'lines' | 'images' | 'dividers' | 'containers'>>(value: T) => ({
    ...value, lines: value.lines.map(project), cells: value.cells.map(project), images: value.images.map(project),
    dividers: value.dividers.map(project), containers: value.containers?.map(project),
  })
  return { ...content(layout), tableFragments: layout.tableFragments?.map(project), pageContent: layout.pageContent.map(content) }
}


/** A mouse selection drag can continue along either edge while its Y still
 * belongs to the active physical slice. This is separate from touch panning. */
export function documentTableDragOffset(region: DocumentTableViewport, point: Pick<LayoutRect, 'x' | 'y'>, scale: number) {
  if (!(scale > 0) || point.y < region.y || point.y > region.y + region.height) return
  const edge = 32 / scale, left = point.x - region.x, right = region.width - left
  const direction = left < edge ? -1 : right < edge ? 1 : 0
  if (!direction) return
  const proximity = Math.min(1, 1 - (direction < 0 ? left : right) / edge)
  const next = clamp(region.scrollLeft + direction * Math.max(1, Math.ceil(proximity * 24 / scale)), region.maxScroll)
  if (next !== region.scrollLeft) return next
}


/** Resolve the authored caret before clipping. A projected glyph entirely
 * outside the horizontal window no longer yields a drawable caret. */
export function documentTableCaretScroll(layout: DocumentLayout, regions: ReadonlyMap<string, DocumentTableViewport>, point: DocumentPoint) {
  if (!regions.size) return
  const line = lineForPoint(layout, point)
  if (!line?.tableRootId || line.repeatedHeader || line.host) return
  const region = regions.get(ownerKey(line))
  if (!region) return
  const caret = caretRect(layout, point)
  if (!caret) return
  const start = caret.x - region.x - region.leading
  const value = documentTableRangeScroll(region, start, start + caret.width)
  if (value !== region.scrollLeft) return { tableId: region.tableId, value }
}
