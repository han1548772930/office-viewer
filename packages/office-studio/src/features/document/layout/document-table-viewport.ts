import { DocHostKind } from '../../../domain/document-kinds'
import { documentCellInsertionBand } from './document-table-text-hit'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentVisualCaretForPoint } from './document-visual-caret'
import { verticalTableCaret } from './document-table-vertical'
import { caretRect, lineForPoint } from './document-layout'
import type { DocumentPoint } from '../model/document-model'
import type { DocumentLayout, LayoutFlowLocation, LayoutRect, LayoutTableFragment, LayoutAuxiliaryContent } from './document-layout-types'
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
  /** Actual hit area where ancestor windows also expose this nested table. */
  visible?: LayoutRect
  depth?: number
}

type Owner = Partial<LayoutFlowLocation> & { page: number }
const ownerKey = (source: Owner, tableId = source.tableRootId) => JSON.stringify([tableId, source.page, source.sectionId, source.sectionFragment, source.column])
const clamp = (offset: number, limit: number) => Number.isFinite(offset) ? Math.min(limit, Math.max(0, offset)) : 0

function tableWindowBounds(layout: DocumentLayout, fragment: LayoutTableFragment) {
  const page = layout.pages[fragment.page]
  if (!page || page.isParityBlank) return
  if (fragment.host) {
    const content = layout.auxiliaryContent?.find(item => item.page === fragment.page
      && sameDocumentBlockHost(item.host, fragment.host) && item.tableFragments.includes(fragment))
      ?? layout.auxiliaryContent?.find(item => item.page === fragment.page && sameDocumentBlockHost(item.host, fragment.host)
        && fragment.y < item.y + item.height && fragment.y + fragment.height > item.y)
    if (!content) return
    const column = content.columns?.find(item => item.index === fragment.column)
    return column ? intersectTableRect(content, column) : content
  }
  if (fragment.floatingTable) return page
  const section = page.sections?.find(item => item.sectionId === fragment.sectionId && item.fragment === fragment.sectionFragment)
  const column = section?.columns.find(item => item.index === fragment.column)
  return column && (section!.columns.length > 1 || page.sections.length > 1) ? column : page.content
}

/** Physical windows share only their source offset. A repeat strip and the
 * following body share one track. Preserve imported geometry for printing. */
export function documentTableViewports(layout: DocumentLayout, viewport: DocumentViewport, traditional: boolean,
  offsets: ReadonlyMap<string, number>): Map<string, DocumentTableViewport> {
  const regions = new Map<string, DocumentTableViewport>()
  const scale = viewport.zoom / 100
  if (!(scale > 0 && viewport.width > 0)) return regions
  const canvasLeft = (viewport.scrollLeft - documentHorizontalSceneOrigin(layout, viewport)) / scale
  for (const fragment of layout.tableFragments ?? []) {
    if (fragment.host && fragment.host.kind !== DocHostKind.Note && fragment.host.kind !== DocHostKind.Story
      || fragment.depth || fragment.tableRootId !== fragment.tableId) continue
    const page = layout.pages[fragment.page]
    if (!page || page.isParityBlank) continue
    const bounds = tableWindowBounds(layout, fragment)
    if (!bounds) continue
    // The desktop provider imports getDocsTableLayoutViewportWidth. A declared
    // size can extend into the right paper margin in traditional body pages.
    // A header/footer already supplies its own trimmed paper coordinates.
    const constrained = bounds !== page.content
    const right = traditional && fragment.explicitTableWidth && !constrained
      ? page.x + page.width - Math.max(page.x, fragment.x)
      : bounds.x + bounds.width - fragment.x
    const threshold = traditional || constrained ? right : bounds.width
    if (threshold <= 0 || fragment.width <= threshold) continue
    const key = ownerKey(fragment), current = regions.get(key)
    if (current) {
      const bottom = Math.max(current.y + current.height, fragment.y + fragment.height)
      current.y = Math.min(current.y, fragment.y)
      current.height = bottom - current.y
      continue
    }
    const inset = 20 / scale
    const left = traditional || constrained ? fragment.x : canvasLeft + inset
    const width = traditional || constrained ? threshold : viewport.width / scale - 2 * inset
    if (width <= 0) continue
    const leading = traditional || constrained ? 0 : Math.max(0, bounds.x - left)
    const virtualWidth = leading + Math.max(width, fragment.width)
    const maxScroll = virtualWidth - width
    if (maxScroll <= 0) continue
    regions.set(key, { key: documentTableTouchKey(fragment), tableId: fragment.tableId,
      x: left, y: fragment.y, width, height: fragment.height, leading, virtualWidth, maxScroll,
      scrollLeft: clamp(offsets.get(fragment.tableId) ?? 0, maxScroll) })
  }
  // Parent windows are established before children. A repeated strip and
  // its continuation can carry the same source nested table.
  const nested = (layout.tableFragments ?? []).filter(item => (!item.host || item.host.kind === DocHostKind.Story || item.host.kind === DocHostKind.Note)
    && item.nestedViewportWidth && item.tableRootId)
    .sort((a, b) => a.depth - b.depth)
  for (const fragment of nested) {
    const width = fragment.nestedViewportWidth!, maxScroll = fragment.width - width
    if (maxScroll <= 0 || width <= 0) continue
    const key = ownerKey(fragment, fragment.tableId), prior = regions.get(key)
    const parents = tableWindowsFor(fragment, regions)
    const x = fragment.x - parents.reduce((sum, parent) => sum + parent.scrollLeft, 0)
    const y = Math.min(prior?.y ?? fragment.y, fragment.y)
    const bottom = Math.max(prior ? prior.y + prior.height : fragment.y, fragment.y + fragment.height)
    const bounds = { x, y, width, height: bottom - y }
    const visible = parents.reduce<LayoutRect>((rect, parent) => intersectTableRect(rect, parent), bounds)
    regions.set(key, { ...bounds, visible, depth: fragment.depth,
      key: documentTableTouchKey(fragment), tableId: fragment.tableId, leading: 0, virtualWidth: fragment.width, maxScroll,
      scrollLeft: clamp(offsets.get(fragment.tableId) ?? 0, maxScroll) })
  }
  return regions
}

function tableWindowsFor(source: Owner, regions: ReadonlyMap<string, DocumentTableViewport>) {
  const chain: DocumentTableViewport[] = []
  const root = regions.get(ownerKey(source))
  if (root) chain.push(root)
  for (const id of source.tableWindowPath ?? []) {
    const region = regions.get(ownerKey(source, id))
    if (region) chain.push(region)
  }
  return chain
}

/** Narrow nested tables may still need one or more ancestors to scroll.
 * Keep direct scrollbar ownership separate from a column-reveal target. */
export function documentTableColumnTarget(fragments: readonly LayoutTableFragment[], regions: ReadonlyMap<string, DocumentTableViewport>,
  tableId: string, preferredKey?: string, page?: number) {
  let fallback: LayoutTableFragment | undefined, onPage: LayoutTableFragment | undefined
  for (const fragment of fragments) {
    if (fragment.tableId !== tableId || !tableWindowsFor(fragment, regions).length) continue
    if (preferredKey && documentTableTouchKey(fragment) === preferredKey) return fragment
    if (fragment.page === page) onPage ??= fragment
    fallback ??= fragment
  }
  return onPage ?? fallback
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

/** Column indexes are inclusive. Use measured widths, including merged slots. */
function columnBounds(widths: readonly number[], start: number, end: number) {
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end >= widths.length) return
  let left = 0, right = 0
  for (let column = 0; column <= end; column++) {
    if (column === start) left = right
    right += widths[column]!
  }
  return { left, right }
}

export function documentTableColumnScroll(region: DocumentTableViewport, widths: readonly number[], start: number, end: number,
  fitOnly = false): number | undefined {
  const bounds = columnBounds(widths, start, end)
  if (!bounds || fitOnly && bounds.right - bounds.left > region.width) return
  return documentTableRangeScroll(region, bounds.left, bounds.right)
}

/** Apply the source column interval to the innermost window, then expose only
 * its resulting visible part to each ancestor. The source layout is immutable. */
export function documentTableColumnOffsets(fragment: LayoutTableFragment, regions: ReadonlyMap<string, DocumentTableViewport>,
  start: number, end: number, fitOnly = false) {
  const bounds = columnBounds(fragment.columnWidths, start, end), chain = tableWindowsFor(fragment, regions)
  if (!bounds || !chain.length || fitOnly && bounds.right - bounds.left > chain[chain.length - 1]!.width) return
  const changes: Array<{ tableId: string; value: number }> = []
  const x = fragment.x - chain.reduce((sum, region) => sum + region.scrollLeft, 0)
  const gridX = x + (fragment.gridInsetLeft ?? 0)
  let left = gridX + bounds.left, right = gridX + bounds.right
  for (let index = chain.length - 1; index >= 0; index--) {
    const region = chain[index]!
    const origin = region.tableId === fragment.tableId ? x : region.x + region.leading - region.scrollLeft
    const value = documentTableRangeScroll(region, left - origin, right - origin)
    if (value !== region.scrollLeft) changes.push({ tableId: region.tableId, value })
    left = Math.max(region.x, left + region.scrollLeft - value)
    right = Math.min(region.x + region.width, right + region.scrollLeft - value)
    if (right <= left) return
  }
  return changes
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
  const trackLeft = Math.max(region.x + region.leading, region.visible?.x ?? region.x)
  const width = (region.visible ? region.visible.x + region.visible.width : region.x + region.width) - trackLeft
  if (!(scale > 0 && width > 0 && region.maxScroll > 0)) return
  if (region.visible && region.visible.height <= 0) return
  const track = { x: trackLeft, y: region.y + region.height + 4 / scale, width, height: 10 / scale }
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
    const previous = cache.get(source)
    if (previous) return previous as T
    const chain = tableWindowsFor(source, regions)
    if (!chain.length) return source
    const dx = -chain.reduce((sum, window) => sum + window.scrollLeft, 0)
    const inner = source.tableInnerClip
    let clip: LayoutRect = source.clip ? translateTableRect(source.clip, dx, 0) : { x: source.x + dx, y: source.y, width: source.width, height: source.height }
    if (inner) clip = { x: source.x + dx + inner.left, width: inner.width, y: clip.y, height: clip.height }
    for (const window of chain) clip = intersectTableRect(clip, window)
    const result = 'glyphs' in source ? translateTableLine(source as unknown as DocumentLayout['lines'][number], dx, 0)
      : translateTableRect(source, dx, 0)
    result.clip = clip
    const outer = chain[0]!
    if (!outer.depth) (result as Owner).tableViewportBounds = { x: outer.x, width: outer.width }
    if ('glyphs' in source) {
      const original = source as unknown as DocumentLayout['lines'][number]
      const projected = result as DocumentLayout['lines'][number]
      if (dx) projected.glyphs.forEach((glyph, index) => {
        if (glyph.imageAtom || glyph.shapeAtom || glyph.chartAtom) glyph.drawingSourceX ??= original.glyphs[index]!.x
      })
      const code = projected.codeBlock
      if (code?.gutterClip) for (const window of chain) code.gutterClip = intersectTableRect(code.gutterClip, window)
    }
    cache.set(source, result)
    return result as T
  }
  const content = <T extends Pick<DocumentLayout, 'cells' | 'lines' | 'images' | 'dividers' | 'containers'>>(value: T) => ({
    ...value, lines: value.lines.map(project), cells: value.cells.map(project), images: value.images.map(project),
    dividers: value.dividers.map(project), containers: value.containers?.map(project),
  })
  return { ...content(layout), tableFragments: layout.tableFragments?.map(project), pageContent: layout.pageContent.map(content),
    ...(layout.sourceBreaks ? { sourceBreaks: layout.sourceBreaks.map(project) } : {}),
    ...(layout.structureFragments ? { structureFragments: layout.structureFragments.map(project) } : {}) }
}


/** Publish story projections through both indexes. Body arrays remain
 * authoritative for the main document, even with a colliding table ID. */
export function projectDocumentStoryTableViewports(layout: DocumentLayout, scoped: DocumentLayout,
  host: DocumentAuxiliaryBlockHost, regions: ReadonlyMap<string, DocumentTableViewport>): DocumentLayout {
  if (!regions.size || host.kind !== DocHostKind.Note && host.kind !== DocHostKind.Story) return layout
  if (host.kind === DocHostKind.Note) {
    // A single note can occur in multiple fragments of the same physical
    // page. Project each fragment separately so a neighbouring column's
    // lines cannot become targets during a click or selection drag.
    const auxiliaryContent = layout.auxiliaryContent?.map(content => {
      if (!sameDocumentBlockHost(content.host, host)) return content
      const view = projectDocumentTableViewports({ ...scoped, ...content, pageContent: [] }, regions)
      return { ...content, lines: view.lines, images: view.images, cells: view.cells,
        dividers: view.dividers, containers: view.containers, tableFragments: view.tableFragments ?? [],
        sourceBreaks: view.sourceBreaks, structureFragments: view.structureFragments }
    })
    return { ...layout, auxiliaryContent }
  }
  const view = projectDocumentTableViewports(scoped, regions)
  const byPage = new Map<number, LayoutAuxiliaryContent>()
  function project(content: LayoutAuxiliaryContent) {
    if (!sameDocumentBlockHost(content.host, host)) return content
    const previous = byPage.get(content.page)
    if (previous) return previous
    const items = view.pageContent[content.page]
    if (!items) return content
    const result = { ...content, lines: items.lines, cells: items.cells, images: items.images, dividers: items.dividers,
      containers: items.containers, tableFragments: (view.tableFragments ?? []).filter(fragment => fragment.page === content.page),
      ...(content.sourceBreaks ? { sourceBreaks: view.sourceBreaks?.filter(item => item.page === content.page) } : {}),
      ...(content.structureFragments ? { structureFragments: view.structureFragments?.filter(item => item.page === content.page) } : {}) }
    byPage.set(content.page, result)
    return result
  }
  return { ...layout, auxiliaryContent: layout.auxiliaryContent?.map(project), pageHeaderFooters: layout.pageHeaderFooters.map(page => {
    const header = page.headerBlockLayout && project(page.headerBlockLayout)
    const footer = page.footerBlockLayout && project(page.footerBlockLayout)
    if (header === page.headerBlockLayout && footer === page.footerBlockLayout) return page
    return { ...page,
      ...(header && header !== page.headerBlockLayout ? { headerBlockLayout: header, headerLayoutLines: header.lines } : {}),
      ...(footer && footer !== page.footerBlockLayout ? { footerBlockLayout: footer, footerLayoutLines: footer.lines } : {}) }
  }) }
}

/** A mouse selection drag can continue along either edge while its Y still
 * belongs to the active physical slice. This is separate from touch panning. */
export function documentTableDragOffset(region: DocumentTableViewport, point: Pick<LayoutRect, 'x' | 'y'>, scale: number) {
  const bounds = region.visible ?? region
  if (!(scale > 0 && bounds.width > 0 && bounds.height > 0) || point.y < bounds.y || point.y > bounds.y + bounds.height) return
  const edge = 32 / scale, left = point.x - bounds.x, right = bounds.width - left
  const direction = left < edge ? -1 : right < edge ? 1 : 0
  if (!direction) return
  const proximity = Math.min(1, 1 - (direction < 0 ? left : right) / edge)
  const next = clamp(region.scrollLeft + direction * Math.max(1, Math.ceil(proximity * 24 / scale)), region.maxScroll)
  if (next !== region.scrollLeft) return next
}


/** Reveal from the innermost cell to the page. Each parent sees the
 * position remaining after the previous adjustment, in document units. */
export function documentTableCaretOffsets(layout: DocumentLayout, regions: ReadonlyMap<string, DocumentTableViewport>, point: DocumentPoint) {
  const changes: Array<{ tableId: string; value: number }> = []
  if (!regions.size) return changes
  const line = lineForPoint(layout, point)
  if (!line?.tableRootId || line.repeatedHeader) return changes
  const chain = tableWindowsFor(line, regions)
  if (!chain.length) return changes
  const inner = line.tableInnerClip
  const caret = inner ? undefined : caretRect(layout, point)
  if (!inner && !caret) return changes
  // Reveal against the unscrolled cell, even if its current viewport is empty.
  const band = inner && line.hiddenCellEndMark && line.verticalBaseline != null
    ? documentCellInsertionBand({ ...line, clip: { x: line.x + inner.left, y: line.y, width: inner.width, height: line.height } }) : line
  const vertical = inner && line.verticalBaseline != null ? verticalTableCaret(band, 0) : undefined
  const width = inner ? Math.min(vertical?.width ?? 1.3, inner.width) : caret!.width
  let x = inner ? Math.max(line.x + inner.left, Math.min(line.x + inner.left + inner.width - width,
    vertical?.x ?? documentVisualCaretForPoint(line, point).x)) : caret!.x
  for (const region of chain) x -= region.scrollLeft
  for (let index = chain.length - 1; index >= 0; index--) {
    const region = chain[index]!
    const start = x - region.x - region.leading + region.scrollLeft
    const value = documentTableRangeScroll(region, start, start + width)
    if (value !== region.scrollLeft) {
      changes.push({ tableId: region.tableId, value })
      x += region.scrollLeft - value
    }
  }
  return changes
}

export function documentTableCaretScroll(layout: DocumentLayout, regions: ReadonlyMap<string, DocumentTableViewport>, point: DocumentPoint) {
  return documentTableCaretOffsets(layout, regions, point)[0]
}
