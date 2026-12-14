import { documentCellInsertionBand, nearestDocumentTableText } from './document-table-text-hit'
import { hitTestDocumentTable, documentTableVisibleRect } from './document-table-interaction'
import { logicalTableLine, verticalTableAdvance, verticalTableCaret, verticalTablePosition } from './document-table-vertical'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentPoint } from '../model/document-model'
import { createRun, sameTarget, targetKey } from '../model/document-model'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { layoutDocumentWithNotes } from './document-note-layout'
import { documentHeadingVisibility } from '../headings/heading-collapse'
import { paragraphListMarkers } from '../model/document-lists'
import { intersectTableRect } from './document-table-measurement'
import { completeDocumentLayout, type DocumentLayout, type DocumentPaginationProgress, type LayoutCell, type LayoutLine, type LayoutMeasurer, type LayoutRect, type LayoutStoryLine } from './document-layout-types'
import { documentVisualCaretForPoint, documentVisualCaretStops, documentVisualHit, documentVisualPoint } from './document-visual-caret'
import { documentPageAtPoint } from './document-viewport'

export type { DocumentLayout, LayoutCell, LayoutColumn, LayoutDivider, LayoutFlowLocation, LayoutGlyph, LayoutImage, LayoutLine, LayoutMeasurer, LayoutPage, LayoutPageContent, LayoutPageHeaderFooter, LayoutRect, LayoutRightTabStop, LayoutSection, LayoutStoryLine, LayoutTableFragment, LayoutTableRowMetric, LayoutTabGlyph, LayoutTabLeader } from './document-layout-types'
export { PAGE_GAP, PAGE_INSET, STORY_LINE_HEIGHT } from './document-layout-types'
export { createTextMeasurer, runFont } from './document-text-layout'

function documentLayoutSteps(model: DocumentModel, measurer: LayoutMeasurer): Generator<DocumentPaginationProgress, DocumentLayout> {
  const visibility = documentHeadingVisibility(model)
  return visibility.blocks === model.blocks ? layoutDocumentWithNotes(model, measurer)
    : layoutDocumentWithNotes({ ...model, blocks: visibility.blocks }, measurer, paragraphListMarkers(model.blocks))
}

export function layoutDocument(model: DocumentModel, measurer: LayoutMeasurer): DocumentLayout {
  return completeDocumentLayout(documentLayoutSteps(model, measurer))
}

export interface DocumentLayoutScheduling {
  checkCurrent(): void
  onProgress?(progress: DocumentPaginationProgress): void
  sliceBudgetMs?: number
}

/** Yield only at completed block boundaries. A provisional note-layout pass
 * stays private until references and page reservations settle. */
export async function layoutDocumentCooperatively(model: DocumentModel, measurer: LayoutMeasurer,
  scheduling: DocumentLayoutScheduling): Promise<DocumentLayout> {
  scheduling.checkCurrent()
  const budget = scheduling.sliceBudgetMs ?? 8
  let limit = performance.now() + budget
  const steps = documentLayoutSteps(model, measurer)
  for (let step = steps.next(); ; step = steps.next()) {
    if (step.done) {
      scheduling.checkCurrent()
      return step.value
    }
    if (performance.now() < limit) continue
    scheduling.onProgress?.(step.value)
    await new Promise<void>(resolve => setTimeout(resolve, 0))
    scheduling.checkCurrent()
    limit = performance.now() + budget
  }
}

export function lineForPoint(layout: DocumentLayout, point: DocumentPoint): LayoutLine | undefined {
  const all = layout.lines.filter((line) => sameTarget(line.target, point))
  const atOffset = (lines: LayoutLine[]) => lines.find((line, index) => point.offset >= line.start && point.offset <= line.end
    && (point.offset < line.end || index === lines.length - 1 || line.end !== lines[index + 1]?.start))
  const preferred = point.pageAffinity === undefined ? [] : all.filter(line => line.page === point.pageAffinity)
  const original = all.filter(line => !line.repeatedHeader)
  return atOffset(preferred) ?? atOffset(original) ?? atOffset(all) ?? original.at(-1) ?? all.at(-1)
}

/** Wrap fragments around a drawing are one physical row in their owning host. */
export function documentPhysicalLineFragments(layout: Pick<DocumentLayout, 'lines'>, line: LayoutLine): LayoutLine[] {
  if (!line.rowKey) return [line]
  return layout.lines.filter(candidate => candidate.rowKey === line.rowKey && candidate.page === line.page
    && candidate.sectionId === line.sectionId && candidate.sectionFragment === line.sectionFragment && candidate.column === line.column
    && candidate.tableCellId === line.tableCellId && !!candidate.repeatedHeader === !!line.repeatedHeader
    && sameTarget(candidate.target, line.target) && sameDocumentBlockHost(candidate.host, line.host))
    .sort((left, right) => (left.fragmentIndex ?? 0) - (right.fragmentIndex ?? 0) || left.start - right.start)
}

export function documentPhysicalLineNavigation(layout: DocumentLayout, point: DocumentPoint, direction: 'up' | 'down' | 'home' | 'end',
  preferredX?: number): DocumentPoint | undefined {
  const line = lineForPoint(layout, point)
  if (!line) return undefined
  const fragments = documentPhysicalLineFragments(layout, line)
  if (direction === 'home' || direction === 'end') {
    const edge = direction === 'home' ? fragments[0]! : fragments.at(-1)!
    const stops = documentVisualCaretStops(logicalTableLine(edge)), right = (direction === 'home') === (edge.direction === 'rtl')
    return documentVisualPoint(edge, right ? stops.at(-1)! : stops[0]!)
  }
  const indices = fragments.map(fragment => layout.lines.indexOf(fragment)), step = direction === 'up' ? -1 : 1
  const adjacent = layout.lines[(step < 0 ? Math.min(...indices) : Math.max(...indices)) + step]
  if (!adjacent) return undefined
  const nextFragments = documentPhysicalLineFragments(layout, adjacent)
  if (line.verticalBaseline != null || adjacent.verticalBaseline != null) {
    // Cursor movement across logical lines retains the inline advance, even
    // if the physical axis changes when entering or leaving a rotated cell.
    const logical = logicalTableLine(line)
    const advance = (preferredX ?? documentVisualCaretForPoint(logical, point).x) - logical.x
    const next = nextFragments[0]!
    return hitTestDocumentLine(next, next.x + advance, verticalTablePosition(next, advance))
  }
  const x = preferredX ?? caretRect(layout, point)?.x ?? line.x
  const distance = (candidate: LayoutLine) => x < candidate.x ? candidate.x - x
    : x > candidate.x + candidate.width ? x - candidate.x - candidate.width : 0
  const next = nextFragments.reduce((best, candidate) => distance(candidate) < distance(best) ? candidate : best)
  return hitTestDocumentLine(next, x)
}

export function documentVisualHorizontalNavigation(layout: DocumentLayout, point: DocumentPoint, direction: 'left' | 'right',
  wordBoundaries?: ReadonlySet<number>): DocumentPoint | undefined {
  const line = lineForPoint(layout, point)
  if (!line) return undefined
  const fragments = documentPhysicalLineFragments(layout, line), stops = fragments.flatMap(fragment => documentVisualCaretStops(logicalTableLine(fragment))
    .map(stop => ({ ...stop, line: fragment }))).sort((a, b) => a.x - b.x || a.offset - b.offset)
  const caret = documentVisualCaretForPoint(logicalTableLine(line), point), index = stops.findIndex(stop => stop.offset === point.offset && Math.abs(stop.x - caret.x) < 1e-6)
  const step = direction === 'left' ? -1 : 1
  if (index >= 0) for (let next = index + step; next >= 0 && next < stops.length; next += step) {
    const stop = stops[next]!
    if (stop.offset === point.offset && Math.abs(stop.x - caret.x) < 1e-6 || wordBoundaries && !wordBoundaries.has(stop.offset)) continue
    return documentVisualPoint(stop.line, stop)
  }
  const indices = fragments.map(fragment => layout.lines.indexOf(fragment)), sourceStep = direction === 'right' ? line.direction === 'rtl' ? -1 : 1 : line.direction === 'rtl' ? 1 : -1
  const adjacent = layout.lines[(sourceStep < 0 ? Math.min(...indices) : Math.max(...indices)) + sourceStep]
  if (!adjacent) return undefined
  const candidates = documentVisualCaretStops(logicalTableLine(adjacent)), enterRight = sourceStep > 0 ? adjacent.direction === 'rtl' : adjacent.direction !== 'rtl'
  return documentVisualPoint(adjacent, enterRight ? candidates.at(-1)! : candidates[0]!)
}

export function documentStoryLayoutLines(layout: DocumentLayout, location: { page: number; area: 'header' | 'footer' }): LayoutStoryLine[] {
  const story = layout.pageHeaderFooters[location.page]
  if (story?.isParityBlank) return []
  return (location.area === 'header' ? story?.headerLayoutLines : story?.footerLayoutLines) ?? []
}

export function documentStoryCaretRect(lines: readonly LayoutStoryLine[], offset: number): LayoutRect | undefined {
  return documentStoryCaret(lines, offset)?.rect
}

/** Keep the writing direction of the resolved line. A physical zero-width
 * end mark cannot be identified by intersecting the resulting caret again. */
export function documentStoryCaret(lines: readonly LayoutStoryLine[], offset: number) {
  const at = (source: LayoutStoryLine, bidiAffinity?: DocumentPoint['bidiAffinity']) => {
    if (source.repeatedHeader) return
    const line = documentCellInsertionBand(source), logical = logicalTableLine(line)
    const x = documentVisualCaretForPoint(logical, { offset, bidiAffinity }).x
    const vertical = line.verticalBaseline != null, clip = line.clip
    const width = clip ? Math.min(1, Math.max(0, clip.width)) : 1
    const box = vertical ? verticalTableCaret(line, x - logical.x) : {
      x: clip ? Math.max(clip.x, Math.min(x, clip.x + clip.width - width)) : x, y: line.y, width, height: line.height,
    }
    const rect = clip ? intersectTableRect(box, clip) : box
    if (rect.width > 0 && rect.height > 0) return { rect, vertical, clip }
  }
  // A cached field may wrap across several lines, all carrying the same object
  // range. Its leading caret uses the first glyph and its trailing caret uses
  // the last glyph, rather than stopping at the first wrapped fragment.
  for (const line of lines) {
    if (line.repeatedHeader) continue
    const next = line.glyphs.find(glyph => glyph.offset === offset)
    if (next) return at(line)
    if (!line.glyphs.length && offset === line.start) return at(line)
  }
  for (let index = lines.length - 1; index >= 0; index--) {
    const line = lines[index]!
    if (line.repeatedHeader) continue
    for (let glyphIndex = line.glyphs.length - 1; glyphIndex >= 0; glyphIndex--) {
      const last = line.glyphs[glyphIndex]!
      if (last.end === offset) return at(line, last.comb ? 'leading' : 'trailing')
    }
    if (!line.glyphs.length && offset === line.end) return at(line)
  }
  const line = lines.find((line, index) => offset >= line.start && (offset < line.end || index === lines.length - 1 || offset === line.end && line.end !== lines[index + 1]?.start)) ?? lines.at(-1)
  if (!line) return undefined
  return at(line)
}

export function hitTestDocumentStory(lines: readonly LayoutStoryLine[], x: number, y: number): number {
  let nearest: LayoutStoryLine | undefined
  let bestDistance = Number.POSITIVE_INFINITY
  for (const source of lines) {
    if (source.repeatedHeader) continue
    const line = documentCellInsertionBand(source)
    const vertical = line.verticalBaseline != null
    const area = line.clip ? intersectTableRect(line, line.clip) : line
    if (line.clip && (line.clip.width <= 0 || line.clip.height <= 0 || area.height <= 0
      || area.width <= 0 && (vertical || line.glyphs.length > 0))) continue
    const start = vertical ? area.x : area.y, extent = vertical ? area.width : area.height
    const cross = vertical ? x : y
    const inside = cross >= start && cross < start + extent
    if (!line.clip && !vertical && inside) return documentVisualHit(line, x).offset
    const edge = vertical ? area.y : area.x, length = vertical ? area.height : area.width, axis = vertical ? y : x
    const outside = Math.max(0, edge - axis, axis - edge - length)
    const distance = (inside ? 0 : Math.abs(cross - start - extent / 2)) + (line.clip ? outside : 0)
    if (distance < bestDistance) { bestDistance = distance; nearest = line }
  }
  if (!nearest) return 0
  const logical = logicalTableLine(nearest)
  return documentVisualHit(logical, nearest.verticalBaseline == null ? x : logical.x + verticalTableAdvance(nearest, y)).offset
}

export function caretRect(layout: DocumentLayout, point: DocumentPoint): LayoutRect | undefined {
  const source = lineForPoint(layout, point)
  if (!source) return undefined
  const line = documentCellInsertionBand(source)
  if (line.verticalBaseline != null) {
    const logical = logicalTableLine(line), advance = documentVisualCaretForPoint(logical, point).x - logical.x
    const caret = verticalTableCaret(line, advance)
    const clipped = line.clip ? intersectTableRect(caret, line.clip) : caret
    return clipped.width > 0 && clipped.height > 0 ? clipped : undefined
  }
  const rawX = documentVisualCaretForPoint(line, point).x
  const image = line.pictureInputAnchorImageId ? layout.images.find(image => image.blockId === line.pictureInputAnchorImageId
    && image.page === line.page && image.tableCellId === line.tableCellId && !!image.repeatedHeader === !!line.repeatedHeader
    && image.sectionFragment === line.sectionFragment && image.column === line.column) : undefined
  const clip = image ? line.clip ? intersectTableRect(image, line.clip) : image : line.clip
  const width = clip ? Math.min(1.3, Math.max(0, clip.width)) : 1.3
  // At an exact-width cell's trailing edge the caret still occupies a visible
  // pixel inside the content clip, rather than intersecting to zero width.
  const x = clip ? Math.max(clip.x, Math.min(rawX, clip.x + clip.width - width)) : rawX
  const inset = Math.min(2, Math.max(0, line.height - 1) / 2)
  const caret = { x, y: line.y + inset, width, height: Math.min(line.height - inset, Math.max(12, line.height - 4)) }
  const clipped = clip ? intersectTableRect(caret, clip) : caret
  return clipped.width > 0 && clipped.height > 0 ? clipped : undefined
}

function visibleLineRect(line: LayoutLine): LayoutRect {
  if (!line.clip) return line
  // A scrolled short/empty code row remains a hit target even when its glyphs are outside the content clip.
  if (line.codeBlock?.gutterX !== undefined) return intersectTableRect(line.verticalBaseline == null
    ? { ...line.clip, y: line.y, height: line.height } : { ...line.clip, x: line.x, width: line.width }, line.clip)
  return intersectTableRect(line, line.clip)
}

export function hitTestDocument(layout: DocumentLayout, x: number, y: number): DocumentPoint | undefined {
  const page = documentPageAtPoint(layout.pages, x, y)
  if (page?.isParityBlank) return undefined
  const pageLines = page ? layout.pageContent[page.index]?.lines ?? [] : layout.lines
  const pageCells = page ? layout.pageContent[page.index]?.cells ?? [] : layout.cells
  const hit = hitTestDocumentTable(layout, x, y)
  let cell: LayoutCell | undefined = hit?.cell
  if (!cell) for (const candidate of pageCells) {
    const visible = candidate.clip ? intersectTableRect(candidate, candidate.clip) : candidate
    if (!(visible.width > 0 && visible.height > 0 && x >= visible.x && x <= visible.x + visible.width
      && y >= visible.y && y <= visible.y + visible.height)) continue
    // Preserve the nested-cell, smaller-area and stable source-order priorities
    // without building and sorting the intersecting-cell array on every move.
    if (!cell || ((cell.depth ?? 0) - (candidate.depth ?? 0)
      || candidate.width * candidate.height - cell.width * cell.height) < 0) cell = candidate
  }
  if (cell?.repeatedHeader || hit?.fragment.repeatedHeader) return undefined
  if (cell?.cellId) {
    const owner = cell
    const bounds = hit ? intersectTableRect(documentTableVisibleRect(owner), documentTableVisibleRect(hit.fragment))
      : documentTableVisibleRect(owner)
    const candidates = pageLines.filter(line => line.tableCellId === owner.cellId && line.page === owner.page
      && line.column === owner.column && line.sectionId === owner.sectionId && line.sectionFragment === owner.sectionFragment
      && !line.repeatedHeader && sameDocumentBlockHost(line.host, owner.host))
    const text = nearestDocumentTableText(candidates, bounds, { x, y })
    if (text && !candidates.some(line => (line.embedded || line.pictureInputAnchorImageId || line.codeBlock)
      && y >= line.y && y <= line.y + line.height)) return hitTestDocumentLine(text, x, y)
    if (!candidates.length) return undefined
  }
  let nearest: LayoutLine | undefined
  let best = Number.POSITIVE_INFINITY, priority = -1
  for (const line of pageLines) {
    if (line.repeatedHeader || cell?.cellId && (line.page !== cell.page || line.column !== cell.column
      || line.sectionId !== cell.sectionId || line.sectionFragment !== cell.sectionFragment || !sameDocumentBlockHost(line.host, cell.host))) continue
    const visible = visibleLineRect(line)
    if (!(visible.width > 0 && visible.height > 0) || cell?.cellId && line.tableCellId !== cell.cellId) continue
    const rank = cell?.cellId ? 2 : documentLineContainsColumnX(layout, line, x) ? 1 : 0
    if (rank < priority) continue
    // A matching column takes precedence over every other line even if its
    // nearest text is farther away. A selected empty cell never falls through.
    if (rank > priority) { priority = rank; best = Number.POSITIVE_INFINITY; nearest = undefined }
    const dy = y < visible.y ? visible.y - y : y > visible.y + visible.height ? y - visible.y - visible.height : 0
    const dx = x < visible.x ? visible.x - x : x > visible.x + visible.width ? x - visible.x - visible.width : 0
    const score = line.verticalBaseline != null ? dx * 8 + dy : dy * 8 + dx
    if (score < best) { best = score; nearest = line }
  }
  return nearest ? hitTestDocumentLine(nearest, x, y) : undefined
}

function documentLineContainsColumnX(layout: DocumentLayout, line: LayoutLine, x: number): boolean {
  const auxiliary = line.host && layout.auxiliaryContent?.find(content => content.page === line.page
    && sameDocumentBlockHost(content.host, line.host) && content.lines.includes(line))
  if (auxiliary) {
    const column = auxiliary.columns?.find(column => column.index === (line.column ?? 0)) ?? auxiliary
    return x >= column.x && x <= column.x + column.width
  }
  const section = layout.pages[line.page]?.sections.find(section => section.fragment === line.sectionFragment)
  const column = section?.columns[line.column ?? 0]
  return !!column && x >= column.x && x <= column.x + column.width
}

/** Resolve a known visual line without re-entering page/cell hit routing. */
export function hitTestDocumentLine(line: LayoutLine, x: number, y?: number): DocumentPoint {
  if (line.verticalBaseline != null) {
    const logical = logicalTableLine(line), axis = y ?? verticalTablePosition(line, 0)
    const position = line.clip ? Math.max(line.clip.y, Math.min(axis, line.clip.y + line.clip.height)) : axis
    return documentVisualPoint(logical, documentVisualHit(logical, logical.x + verticalTableAdvance(line, position)))
  }
  const visibleX = line.clip ? Math.max(line.clip.x, Math.min(x, line.clip.x + line.clip.width)) : x
  return documentVisualPoint(line, documentVisualHit(line, visibleX))
}

export function hitTestChecklist(layout: DocumentLayout, x: number, y: number): string | undefined {
  const line = layout.lines.find(candidate => {
    if (!candidate.checklist) return false
    const bounds = { x: candidate.x - 28, y: candidate.y, width: 22, height: candidate.height }
    const visible = candidate.clip ? intersectTableRect(bounds, candidate.clip) : bounds
    return visible.width > 0 && visible.height > 0 && y >= visible.y && y <= visible.y + visible.height && x >= visible.x && x <= visible.x + visible.width
  })
  return line?.checklist?.blockId
}

export function linesByTarget(layout: DocumentLayout): Map<string, LayoutLine[]> {
  const map = new Map<string, LayoutLine[]>()
  layout.lines.forEach((line) => map.set(targetKey(line.target), [...(map.get(targetKey(line.target)) ?? []), line]))
  return map
}

export const emptyLayout = (): DocumentLayout => ({ width: 850, height: 1179, pages: [], pageContent: [], lines: [], cells: [], images: [], dividers: [], columnSeparators: [], pageHeaderFooters: [], headings: [] })
export const defaultRun = createRun
