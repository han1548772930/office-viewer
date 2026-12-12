import type { LayoutLine, LayoutRect, LayoutStoryLine } from './document-layout-types'
import { documentTableVisibleContent, intersectTableRect } from './document-table-measurement'

type Point = Pick<LayoutRect, 'x' | 'y'>

/** Only the editor needs a non-empty insertion band. The hidden end mark
 * stays zero-height in measurement, page cuts and printed output. */
export function documentCellInsertionBand<T extends LayoutStoryLine>(line: T): T {
  if (!line.hiddenCellEndMark || !line.clip || !line.cellEndCaretExtent) return line
  const { clip } = line
  if (clip.width <= 0 || clip.height <= 0) return line
  if (line.verticalBaseline != null) {
    const width = Math.min(line.cellEndCaretExtent, clip.width)
    return { ...line, width, x: Math.max(clip.x, Math.min(line.x - width, clip.x + clip.width - width)) }
  }
  const height = Math.min(line.cellEndCaretExtent, clip.height)
  return { ...line, height, y: Math.max(clip.y, Math.min(line.y, clip.y + clip.height - height)) }
}

/** Body and cell candidate lists stay separate. No other table may supply
 * a fallback glyph when the active cell has no addressable text. */
export function nearestDocumentTableText(lines: readonly LayoutLine[], bounds: LayoutRect, { x, y }: Point) {
  let nearest: LayoutLine | undefined, rank = -1, vertical = Infinity, horizontal = Infinity
  for (const line of lines) {
    if (line.repeatedHeader || line.embedded || line.pictureInputAnchorImageId) continue
    const source = documentCellInsertionBand(line)
    const area = intersectTableRect(documentTableVisibleContent(source), bounds)
    if (area.width <= 0 || area.height <= 0) continue
    const rotated = line.verticalBaseline != null
    const cross = rotated ? x : y, inline = rotated ? y : x
    const low = rotated ? area.x : area.y, high = low + (rotated ? area.width : area.height)
    const start = rotated ? area.y : area.x, end = start + (rotated ? area.height : area.width)
    const band = cross >= low && cross <= high
    let exact = false, dx = Infinity
    for (const glyph of line.glyphs) {
      const from = rotated ? glyph.y : glyph.x, to = from + (rotated ? glyph.height : glyph.width)
      if (!glyph.text || glyph.note?.role === 'bodyLabel' || glyph.end <= glyph.offset || to < start || from > end) continue
      if (band && inline >= start && inline <= end && inline >= from && inline <= to) exact = true
      dx = Math.min(dx, Math.abs(inline - to))
    }
    if (dx === Infinity) {
      if (line.start !== line.end) continue
      dx = Math.abs(inline - (rotated ? line.y : line.x))
    }
    const priority = exact ? 2 : band ? 1 : 0, dy = band ? 0 : Math.abs(cross - (rotated ? source.x : source.y + source.height))
    if (priority > rank || priority === rank && (dy < vertical || dy === vertical && dx < horizontal)) {
      nearest = line
      rank = priority
      vertical = dy
      horizontal = dx
      if (exact) break
    }
  }
  return nearest
}

