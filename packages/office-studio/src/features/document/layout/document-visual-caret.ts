import type { LayoutGlyph, LayoutLine, LayoutStoryLine } from './document-layout-types'
import type { DocumentPoint } from '../model/document-model'
import { documentCombCaretX } from './document-form-comb-layout'

export interface DocumentVisualCaret { x: number; offset: number; affinity: 'leading' | 'trailing' }
/** Several painted glyphs can share one atomic source range (cached fields).
 * Their two edit boundaries cover the complete display, not one fragment. */
export function documentVisualCaretStops(line: Pick<LayoutStoryLine, 'glyphs' | 'x' | 'start' | 'end'>): DocumentVisualCaret[] {
  const spans = new Map<string, { glyph: LayoutGlyph; left: number; right: number }>()
  for (const glyph of line.glyphs) {
    if (glyph.note?.role === 'bodyLabel') continue
    const key = `${glyph.offset}:${glyph.end}`, existing = spans.get(key)
    if (existing) { existing.left = Math.min(existing.left, glyph.x); existing.right = Math.max(existing.right, glyph.x + glyph.width) }
    else spans.set(key, { glyph, left: glyph.x, right: glyph.x + glyph.width })
  }
  const stops: DocumentVisualCaret[] = []
  for (const { glyph, left, right } of spans.values()) {
    stops.push({ x: glyph.direction === 'rtl' ? right : left, offset: glyph.offset, affinity: 'leading' },
      { x: glyph.direction === 'rtl' ? left : right, offset: glyph.end, affinity: 'trailing' })
    for (const caret of glyph.comb?.carets ?? []) stops.push({ x: glyph.x + documentCombCaretX(glyph, caret.x),
      offset: glyph.offset + caret.offset, affinity: 'leading' })
    for (const caret of glyph.shaped?.carets ?? []) {
      const offset = glyph.offset + caret.offset
      if (offset > glyph.offset && offset < glyph.end) stops.push({ x: glyph.x + caret.x, offset, affinity: 'leading' })
    }
  }
  if (!stops.length) {
    const label = line.glyphs.find(glyph => glyph.note?.role === 'bodyLabel')
    stops.push({ x: label ? label.x + label.width : line.x, offset: line.start, affinity: 'leading' })
  }
  stops.sort((a, b) => a.x - b.x || a.offset - b.offset || (a.affinity === b.affinity ? 0 : a.affinity === 'leading' ? -1 : 1))
  const leadingPositions = new Map<number, Set<number>>()
  for (const stop of stops) if (stop.affinity === 'leading') {
    const positions = leadingPositions.get(stop.offset) ?? new Set<number>()
    positions.add(stop.x); leadingPositions.set(stop.offset, positions)
  }
  const unique: DocumentVisualCaret[] = []
  for (const stop of stops) {
    const previous = unique.at(-1)
    if (!previous || stop.x !== previous.x || stop.offset !== previous.offset) unique.push(stop)
    // A comb's content end and outer edge share an offset. At its outer edge,
    // the next glyph's leading stop must not erase the trailing affinity.
    else if (stop.affinity === 'trailing' && (leadingPositions.get(stop.offset)?.size ?? 0) > 1) unique[unique.length - 1] = stop
  }
  return unique
}
export function documentVisualCaretForPoint(line: Pick<LayoutStoryLine, 'glyphs' | 'x' | 'start' | 'end'>, point: Pick<DocumentPoint, 'offset' | 'bidiAffinity'>): DocumentVisualCaret {
  const stops = documentVisualCaretStops(line), exact = stops.filter(stop => stop.offset === point.offset)
  return exact.find(stop => stop.affinity === point.bidiAffinity) ?? exact.find(stop => stop.affinity === 'leading') ?? exact[0]
    ?? stops.reduce((best, stop) => Math.abs(stop.offset - point.offset) < Math.abs(best.offset - point.offset) ? stop : best)
}
export function documentVisualHit(line: Pick<LayoutStoryLine, 'glyphs' | 'x' | 'start' | 'end'>, x: number): DocumentVisualCaret {
  return documentVisualCaretStops(line).reduce((best, stop) => Math.abs(stop.x - x) < Math.abs(best.x - x) ? stop : best)
}
export function documentVisualPoint(line: LayoutLine, stop: DocumentVisualCaret): DocumentPoint {
  return { ...line.target, offset: stop.offset, pageAffinity: line.page, bidiAffinity: stop.affinity }
}
