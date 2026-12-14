import type { DocumentPoint } from '../model/document-model'
import { documentBlockHostId, sameDocumentBlockHost } from '../model/document-block-host'
import { lineForPoint } from './document-layout'
import type { DocumentLayout, LayoutAuxiliaryContent, LayoutContainerDecoration, LayoutLine, LayoutRect } from './document-layout-types'

export type DocumentCodeScrollOffsets = Readonly<Record<string, number>>
export interface DocumentCodeScrollRegion {
  vertical?: 'down' | 'up'
  key: string
  container: LayoutContainerDecoration
  clip: LayoutRect
  maxScroll: number
}

export function documentCodeScrollKey(container: Pick<LayoutContainerDecoration, 'blockId' | 'host'>): string {
  return JSON.stringify([container.host ? `${container.host.kind}:${documentBlockHostId(container.host)}` : 'body', container.blockId])
}

function intersect(left: LayoutRect, right: LayoutRect): LayoutRect {
  const x = Math.max(left.x, right.x), y = Math.max(left.y, right.y)
  return { x, y, width: Math.max(0, Math.min(left.x + left.width, right.x + right.width) - x),
    height: Math.max(0, Math.min(left.y + left.height, right.y + right.height) - y) }
}
function codeContainers(layout: DocumentLayout): LayoutContainerDecoration[] {
  const seen = new Set<LayoutContainerDecoration>(), result: LayoutContainerDecoration[] = []
  const collect = (containers?: readonly LayoutContainerDecoration[]) => {
    for (const container of containers ?? []) if (container.kind === 'code' && !seen.has(container)) {
      seen.add(container); result.push(container)
    }
  }
  collect(layout.containers)
  for (const content of layout.pageContent) collect(content.containers)
  for (const content of layout.auxiliaryContent ?? []) collect(content.containers)
  for (const content of layout.noteDecorations ?? []) collect(content.containers)
  return result
}

function codeLinesByContainer(layout: DocumentLayout): Map<string, LayoutLine[]> {
  const seen = new Set<LayoutLine>(), result = new Map<string, LayoutLine[]>()
  const collect = (lines: readonly LayoutLine[]) => {
    for (const line of lines) {
      const id = line.codeBlock?.containerId
      if (id === undefined || seen.has(line)) continue
      seen.add(line)
      const existing = result.get(id)
      if (existing) existing.push(line)
      else result.set(id, [line])
    }
  }
  collect(layout.lines)
  for (const content of layout.pageContent) collect(content.lines)
  for (const content of layout.auxiliaryContent ?? []) collect(content.lines)
  for (const content of layout.noteDecorations ?? []) collect(content.lines)
  return result
}

function ownsLine(container: LayoutContainerDecoration, line: LayoutLine): boolean {
  return container.blockId === line.codeBlock?.containerId && container.page === line.page && sameDocumentBlockHost(container.host, line.host)
    && line.y + line.height > container.y && line.y < container.y + container.height
    && line.x >= container.x - 1e-6 && line.x <= container.x + container.width + 1e-6
}

/** Use increasing coordinates for all three inline directions. */
function inlineStart(box: LayoutRect, direction: DocumentCodeScrollRegion['vertical']): number {
  return direction === 'up' ? -box.y - box.height : direction === 'down' ? box.y : box.x
}
function inlineEnd(box: LayoutRect, direction: DocumentCodeScrollRegion['vertical']): number {
  return inlineStart(box, direction) + (direction ? box.height : box.width)
}

/** Fragment clips use physical geometry; one view offset is shared by the block's fragments. */
export function documentCodeScrollRegions(layout: DocumentLayout): DocumentCodeScrollRegion[] {
  const containers = codeContainers(layout)
  // Ordinary documents need no line/glyph enumeration to establish that there
  // is no code viewport. Index only code rows when at least one frame exists.
  if (!containers.length) return []
  const lines = codeLinesByContainer(layout), regions: DocumentCodeScrollRegion[] = []
  for (const container of containers) {
    let first: LayoutLine | undefined, right = Number.NEGATIVE_INFINITY
    let vertical: DocumentCodeScrollRegion['vertical']
    for (const line of lines.get(container.blockId) ?? []) {
      if (!ownsLine(container, line)) continue
      first ??= line
      if (first.verticalBaseline != null) vertical = first.bottomToTop ? 'up' : 'down'
      if (container.codeWrap !== false) break
      right = Math.max(right, inlineEnd(line, vertical))
      // Long unwrapped code rows can exceed the JS argument-count limit; each
      // glyph/tab contributes to the same maximum without a spread or copy.
      for (const glyph of line.glyphs) right = Math.max(right, inlineEnd(glyph, vertical))
      for (const position of line.tabBars ?? []) right = Math.max(right, inlineStart(line, vertical) + position - line.x)
    }
    if (!first) continue
    const leftInset = first.codeBlock?.showLineNumbers ? 44 : 12
    const extent = vertical ? container.height : container.width
    const inset = Math.min(leftInset, Math.max(0, extent - 1))
    const length = Math.max(1, extent - inset - 12)
    const content: LayoutRect = vertical
      ? { x: container.x, width: container.width, y: container.y + (vertical === 'up' ? extent - inset - length : inset), height: length }
      : { x: container.x + inset, y: container.y, width: length, height: container.height }
    const clip = container.clip ? intersect(content, container.clip) : content
    right = Math.max(inlineStart(clip, vertical), right)
    regions.push({ key: documentCodeScrollKey(container), container, clip, ...(vertical ? { vertical } : {}),
      maxScroll: container.codeWrap === false ? Math.max(0, right + 1.3 - inlineEnd(clip, vertical)) : 0 })
  }
  const maxima = new Map<string, number>()
  for (const region of regions) maxima.set(region.key, Math.max(maxima.get(region.key) ?? 0, region.maxScroll))
  return regions.map(region => ({ ...region, maxScroll: maxima.get(region.key)! }))
}

export function clampDocumentCodeScrollOffsets(layout: DocumentLayout, offsets: DocumentCodeScrollOffsets,
  regions: readonly DocumentCodeScrollRegion[] = documentCodeScrollRegions(layout)): Record<string, number> {
  const result: Record<string, number> = {}
  for (const region of regions) {
    const value = offsets[region.key]
    if (typeof value === 'number' && Number.isFinite(value)) result[region.key] = Math.min(region.maxScroll, Math.max(0, value))
  }
  return result
}

/** The authoritative layout stays unchanged. Render, hit testing and input share this projection. */
export function projectDocumentCodeScroll(layout: DocumentLayout, offsets: DocumentCodeScrollOffsets,
  regions: readonly DocumentCodeScrollRegion[] = documentCodeScrollRegions(layout)): DocumentLayout {
  if (!regions.length) return layout
  const regionsByContainer = new Map<string, DocumentCodeScrollRegion[]>()
  for (const region of regions) {
    const existing = regionsByContainer.get(region.container.blockId)
    if (existing) existing.push(region)
    else regionsByContainer.set(region.container.blockId, [region])
  }
  const projected = new Map<LayoutLine, LayoutLine>()
  const line = (source: LayoutLine): LayoutLine => {
    const existing = projected.get(source)
    if (existing) return existing
    if (source.codeBlock?.containerId === undefined) return source
    let region: DocumentCodeScrollRegion | undefined
    for (const candidate of regionsByContainer.get(source.codeBlock.containerId) ?? []) if (ownsLine(candidate.container, source)
      && (!region || candidate.container.width * candidate.container.height < region.container.width * region.container.height)) region = candidate
    if (!region) return source
    const requested = offsets[region.key] ?? 0, offset = Number.isFinite(requested) ? Math.max(0, Math.min(requested, region.maxScroll)) : 0
    const clip = source.clip ? intersect(region.clip, source.clip) : region.clip
    const gutter = region.container.clip ? intersect(region.container, region.container.clip) : { ...region.container }
    const gutterClip = source.clip ? intersect(gutter, source.clip) : gutter
    const dx = region.vertical ? 0 : -offset
    const dy = region.vertical === 'up' ? offset : region.vertical === 'down' ? -offset : 0
    // The line matrix follows the scrolled origin. Compensate in its
    // logical coordinates so the gutter stays fixed in the physical clip.
    const result = { ...source, x: source.x + dx, y: source.y + dy, baseline: source.baseline + dy, clip,
      ...(source.tabBars ? { tabBars: source.tabBars.map(position => position + dx) } : {}),
      ...(source.markerStyle ? { markerStyle: { ...source.markerStyle, x: source.markerStyle.x + dx } } : {}),
      codeBlock: { ...source.codeBlock!, gutterX: source.x + (region.vertical ? offset : 0), gutterClip },
      glyphs: source.glyphs.map(glyph => ({ ...glyph, x: glyph.x + dx, y: glyph.y + dy })) }
    projected.set(source, result)
    return result
  }
  const auxiliary = (content: LayoutAuxiliaryContent): LayoutAuxiliaryContent => ({ ...content, lines: content.lines.map(line) })
  return { ...layout, lines: layout.lines.map(line), pageContent: layout.pageContent.map(content => ({ ...content, lines: content.lines.map(line) })),
    ...(layout.auxiliaryContent ? { auxiliaryContent: layout.auxiliaryContent.map(auxiliary) } : {}),
    ...(layout.noteDecorations ? { noteDecorations: layout.noteDecorations.map(content => ({ ...content, lines: content.lines.map(line) })) } : {}),
    pageHeaderFooters: layout.pageHeaderFooters.map(content => ({ ...content,
      ...(content.headerBlockLayout ? { headerBlockLayout: auxiliary(content.headerBlockLayout) } : {}),
      ...(content.footerBlockLayout ? { footerBlockLayout: auxiliary(content.footerBlockLayout) } : {}) })) }
}

/** Use the raw glyph position: caretRect deliberately clamps the visible caret to its clip. */
export function documentCodeCaretScrollOffset(layout: DocumentLayout, point: DocumentPoint, offsets: DocumentCodeScrollOffsets,
  regions?: readonly DocumentCodeScrollRegion[]): { key: string; offset: number } | undefined {
  const line = lineForPoint(layout, point)
  if (!line?.codeBlock?.containerId) return undefined
  const region = (regions ?? documentCodeScrollRegions(layout)).find(region => ownsLine(region.container, line))
  if (!region || region.clip.width <= 0 || region.clip.height <= 0) return undefined
  const { vertical, clip } = region
  let x = inlineStart(line, vertical)
  for (const glyph of line.glyphs) {
    if (glyph.note?.role === 'bodyLabel') continue
    x = inlineEnd(glyph, vertical)
    if (point.offset <= glyph.offset) { x = inlineStart(glyph, vertical); break }
  }
  const current = offsets[region.key] ?? 0
  const inset = Math.min(8, (vertical ? clip.height : clip.width) / 4)
  const left = inlineStart(clip, vertical) + inset, right = inlineEnd(clip, vertical) - inset - 1.3
  const desired = x - current < left ? x - left : x - current > right ? x - right : current
  return { key: region.key, offset: Math.max(0, Math.min(region.maxScroll, desired)) }
}
