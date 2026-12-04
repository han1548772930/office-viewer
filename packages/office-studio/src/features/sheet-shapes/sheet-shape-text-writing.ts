import type { DrawingAffineMatrix } from '../../domain/drawing-affine.ts'
import type { SheetShapeText } from '../../domain/sheet-shapes.ts'
import type { LayoutGlyph, LayoutLine, LayoutMeasurer } from '../document/layout/document-layout-types.ts'
import { documentBidiInvisible } from '../document/layout/document-bidi-line.ts'
import { documentShapingContext, type DocumentShapedCluster, type DocumentShapedText, type DocumentShapingContext } from '../document/layout/document-shaped-text.ts'

type Direction = SheetShapeText['direction']
export function sheetShapeTextVertical(direction: Direction): boolean { return !!direction && direction !== 'horizontal' }
export function sheetShapeTextWritingMatrix(direction: Direction, width: number, height: number): DrawingAffineMatrix {
  if (direction === 'vertical270') return { a: 0, b: -1, c: 1, d: 0, e: 0, f: height }
  return sheetShapeTextVertical(direction) ? { a: 0, b: 1, c: -1, d: 0, e: width, f: 0 } : { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }
}
export function sheetShapeTextLeftToRightLines(direction: Direction): boolean { return direction === 'stacked' || direction === 'mongolianVertical' }
export function sheetShapeTextUprightGlyph(direction: Direction, text: string): boolean {
  if (!text || documentBidiInvisible(text)) return false
  if (direction === 'stacked' || direction === 'wordArtVerticalRtl') return true
  // East Asian ideographs/syllabaries and symbols retain their orientation;
  // alphabetic sequences continue to use the shared directional shaper.
  return direction === 'eastAsianVertical' && /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Extended_Pictographic}\u3000-\u303f\ufe10-\ufe1f\ufe30-\ufe4f\uff01-\uff60]/u.test(text)
}
function fontPixels(font: string): number { return Number(/([\d.]+)px/u.exec(font)?.[1] ?? 16) }

/** Only the inline advances/orientation adapt. Font discovery, bidi, cluster
 * outlines and shaping contexts still come from the ordinary Docs measurer. */
export function sheetShapeTextWritingMeasurer(direction: Direction, original: LayoutMeasurer): {
  measurer: LayoutMeasurer; glyphTransform(glyph: LayoutGlyph, line: LayoutLine): DrawingAffineMatrix | undefined
} {
  const horizontalWidths = new WeakMap<DocumentShapedCluster, number>(), segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' })
  const parts = (text: string) => {
    const result: Array<{ text: string; start: number; upright: boolean }> = []
    for (const part of segmenter.segment(text)) {
      const upright = sheetShapeTextUprightGlyph(direction, part.segment), previous = result.at(-1)
      if (!upright && previous && !previous.upright) previous.text += part.segment
      else result.push({ text: part.segment, start: part.index, upright })
    }
    return result
  }
  const shape = (text: string, font: string, bidi: 'ltr' | 'rtl', context: DocumentShapingContext | undefined, native: boolean): DocumentShapedText | undefined => {
    if (!parts(text).some(part => part.upright) && !documentBidiInvisible(text)) return native ? original.nativeShape?.(text, font, bidi) : original.shape?.(text, font, bidi, context)
    const clusters: DocumentShapedCluster[] = []; let width = 0, byteLength = 0
    const prefix = context?.before ?? '', suffix = context?.after ?? '', full = prefix + text + suffix
    for (const part of parts(text)) {
      if (documentBidiInvisible(part.text)) {
        // Keep source addresses for controls without assigning an upright cell
        // advance or asking a fallback font to paint the invisible character.
        clusters.push({ native, start: part.start, end: part.start + part.text.length, width: 0, paths: [],
          ascender: 0, descender: 0, carets: [{ offset: 0, x: 0 }, { offset: part.text.length, x: 0 }] })
        continue
      }
      const frame = documentShapingContext(full, prefix.length + part.start, prefix.length + part.start + part.text.length)
      const shaped = native ? original.nativeShape?.(part.text, font, bidi) : original.shape?.(part.text, font, bidi, frame)
      if (!shaped) return undefined
      byteLength += shaped.byteLength
      for (const source of shaped.clusters) {
        const advance = part.upright ? fontPixels(font) : source.width, ratio = source.width > 1e-9 ? advance / source.width : 1
        const cluster = { ...source, start: source.start + part.start, end: source.end + part.start, width: advance,
          carets: source.carets.map(caret => ({ ...caret, x: caret.x * ratio })) }
        horizontalWidths.set(cluster, source.width); clusters.push(cluster); width += advance
      }
    }
    return { text, direction: bidi, clusters, width, byteLength }
  }
  const measurer: LayoutMeasurer = { ...original,
    measure(text, font, bidi = 'ltr') { return parts(text).reduce((sum, part) => sum + (documentBidiInvisible(part.text) ? 0 : part.upright ? fontPixels(font) : original.measure(part.text, font, bidi)), 0) },
    ...(original.shape ? { shape: (text: string, font: string, bidi: 'ltr' | 'rtl', context?: DocumentShapingContext) => shape(text, font, bidi, context, false) } : {}),
    ...(original.nativeShape ? { nativeShape: (text: string, font: string, bidi: 'ltr' | 'rtl') => shape(text, font, bidi, undefined, true)! } : {}) }
  return { measurer, glyphTransform(glyph, line) {
    const displayed = glyph.displayText ?? glyph.text
    if (!sheetShapeTextUprightGlyph(direction, displayed) || !displayed || displayed === '\t') return undefined
    const width = glyph.shaped ? horizontalWidths.get(glyph.shaped) ?? original.measure(displayed, glyph.font, glyph.direction) : original.measure(displayed, glyph.font, glyph.direction)
    const sourceX = glyph.x + width / 2, sourceY = line.baseline - fontPixels(glyph.font) * .35,
      targetX = glyph.x + glyph.width / 2, targetY = line.y + line.height / 2
    return { a: 0, b: -1, c: 1, d: 0, e: targetX - sourceY, f: targetY + sourceX }
  } }
}
