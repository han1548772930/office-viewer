import type { PdfTextSpan } from '../../features/pdf/pdf-native-client.ts'
import type { PdfRectangle } from '../../features/pdf/pdf-link-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'

export interface PdfPagePoint { x: number; y: number }
export interface PdfTextPosition { span: number; offset: number }
export interface PdfTextSelection { anchor: PdfTextPosition; active: PdfTextPosition }

function distance(rect: PdfRectangle, point: PdfPagePoint, vertical: boolean): number {
  const x = Math.max(rect.x - point.x, 0, point.x - rect.x - rect.width)
  const y = Math.max(rect.y - point.y, 0, point.y - rect.y - rect.height)
  return vertical ? x * x * 4 + y * y : x * x + y * y * 4
}

export function pdfTextPosition(spans: readonly PdfTextSpan[], point: PdfPagePoint, rotation: PdfPage['rotation'], extend: boolean): PdfTextPosition | undefined {
  const vertical = rotation === 90 || rotation === 270
  let nearest = Infinity, chosen = -1
  for (let index = 0; index < spans.length; index++) {
    const span = spans[index]!
    if (!span.text) continue
    const next = distance(span.rectangle, point, vertical)
    if (next >= nearest) continue
    chosen = index
    nearest = next
    if (next === 0) break
  }
  const span = spans[chosen]
  if (!span || (!extend && nearest > 0)) return undefined
  const centerX = (rect: PdfRectangle) => rect.x + rect.width / 2
  const centerY = (rect: PdfRectangle) => rect.y + rect.height / 2
  const first = span.glyphs[0], last = span.glyphs[span.glyphs.length - 1]
  const dx = first && last ? centerX(last.rectangle) - centerX(first.rectangle) : 0
  const dy = first && last ? centerY(last.rectangle) - centerY(first.rectangle) : 0
  const useY = dx || dy ? Math.abs(dy) > Math.abs(dx) : vertical
  const direction = dx || dy ? Math.sign(useY ? dy : dx) : rotation < 180 ? 1 : -1
  const center = useY ? centerY : centerX
  const coordinate = useY ? point.y : point.x
  let offset = (coordinate - center(span.rectangle)) * direction < 0 ? 0 : span.text.length
  nearest = Infinity
  for (const glyph of span.glyphs) {
    const next = distance(glyph.rectangle, point, useY)
    if (next >= nearest) continue
    nearest = next
    offset = (coordinate - center(glyph.rectangle)) * direction < 0 ? glyph.start : glyph.end
    if (next === 0) break
  }
  return { span: chosen, offset }
}

function ordered(selection: PdfTextSelection): readonly [PdfTextPosition, PdfTextPosition] {
  const { anchor, active } = selection
  return anchor.span < active.span || (anchor.span === active.span && anchor.offset <= active.offset) ? [anchor, active] : [active, anchor]
}

export function pdfTextBounds(span: PdfTextSpan): readonly [number, number] {
  return [span.glyphs[0]?.start ?? 0, span.glyphs[span.glyphs.length - 1]?.end ?? 0]
}

function offsets(span: PdfTextSpan, index: number, from: PdfTextPosition, to: PdfTextPosition): readonly [number, number] {
  const [first, last] = pdfTextBounds(span)
  return [index === from.span ? Math.max(first, from.offset) : first, index === to.span ? Math.min(last, to.offset) : last]
}

function mergeAdjacent(left: PdfRectangle, right: PdfRectangle): PdfRectangle | undefined {
  const overlapX = Math.min(left.x + left.width, right.x + right.width) - Math.max(left.x, right.x)
  const overlapY = Math.min(left.y + left.height, right.y + right.height) - Math.max(left.y, right.y)
  const horizontal = overlapY >= Math.min(left.height, right.height) * .8 && overlapX >= -Math.min(left.height, right.height) * .22
  const vertical = overlapX >= Math.min(left.width, right.width) * .8 && overlapY >= -Math.min(left.width, right.width) * .22
  if (!horizontal && !vertical) return undefined
  const x = Math.min(left.x, right.x), y = Math.min(left.y, right.y)
  return { x, y, width: Math.max(left.x + left.width, right.x + right.width) - x, height: Math.max(left.y + left.height, right.y + right.height) - y }
}

export function pdfSelectionRectangles(spans: readonly PdfTextSpan[], selection: PdfTextSelection): readonly PdfRectangle[] {
  const [from, to] = ordered(selection)
  const rectangles: PdfRectangle[] = []
  for (let index = from.span; index <= to.span; index++) {
    const span = spans[index]!
    const [start, end] = offsets(span, index, from, to)
    if (start >= end) continue
    if (start === 0 && end === span.text.length) {
      rectangles.push(span.rectangle)
      continue
    }
    let line: PdfRectangle | undefined
    for (const glyph of span.glyphs) {
      if (glyph.start >= end) break
      if (glyph.end <= start) continue
      const merged = line && mergeAdjacent(line, glyph.rectangle)
      if (merged) line = merged
      else {
        if (line) rectangles.push(line)
        line = glyph.rectangle
      }
    }
    if (line) rectangles.push(line)
  }
  return rectangles
}

export function pdfSelectionText(spans: readonly PdfTextSpan[], selection: PdfTextSelection): string {
  const [from, to] = ordered(selection)
  const pieces: string[] = []
  for (let index = from.span; index <= to.span; index++) {
    const span = spans[index]!
    const [start, end] = offsets(span, index, from, to)
    if (start >= end) continue
    if (pieces.length) pieces.push(span.separatorBefore)
    pieces.push(span.text.slice(start, end))
  }
  return pieces.join('')
}

export function stepPdfTextPosition(spans: readonly PdfTextSpan[], current: PdfTextPosition, direction: -1 | 1): PdfTextPosition {
  const span = spans[current.span]!
  const [first, last] = pdfTextBounds(span)
  if (direction === 1 && current.offset < last) {
    const index = span.glyphs.findIndex(glyph => glyph.end > current.offset)
    return { span: current.span, offset: index < 0 ? last : span.glyphs[index]!.end }
  }
  if (direction === -1 && current.offset > first) {
    for (let index = span.glyphs.length - 1; index >= 0; index--) {
      const glyph = span.glyphs[index]!
      if (glyph.start < current.offset) return { span: current.span, offset: glyph.start }
    }
    return { span: current.span, offset: first }
  }
  const next = current.span + direction
  return spans[next] ? { span: next, offset: pdfTextBounds(spans[next]!)[direction === 1 ? 0 : 1] } : current
}
