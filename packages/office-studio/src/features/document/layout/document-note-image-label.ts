import type { LayoutImage, LayoutMeasurer, LayoutNoteGlyphDisplay } from './document-layout-types'
import { wrapRuns } from './document-text-layout'

/** Reuse the normal leading note glyph, without introducing a source run,
 * paragraph, line target or caret into an image-only block story. */
export function measureDocumentNoteImageLabel(leading: LayoutNoteGlyphDisplay | undefined, measurer: LayoutMeasurer) {
  if (!leading?.label) return undefined
  const line = wrapRuns([], Number.MAX_SAFE_INTEGER, measurer, false, undefined, undefined, { leading })[0]
  const raw = line?.glyphs.find(item => item.note?.role === 'bodyLabel')
  if (!line || !raw) return undefined
  const vertical = raw.run.verticalAlign === 'superscript' ? -raw.run.fontSize * 0.4
    : raw.run.verticalAlign === 'subscript' ? raw.run.fontSize * 0.2 : 0
  const ascent = (line.ascent ?? line.fontHeight * 0.82) - Math.min(0, vertical)
  const descent = line.fontHeight - (line.ascent ?? line.fontHeight * 0.82) + Math.max(0, vertical)
  return { width: raw.width, height: ascent + descent,
    place(x: number, y: number, height: number) {
      const top = y + height - (ascent + descent)
      return { glyph: { ...raw, x, y: top, height: ascent + descent }, baseline: top + ascent + vertical }
    } }
}

export function documentNoteImageLabel(image: LayoutImage) {
  const label = image.noteBodyLabel
  if (!label) return undefined
  const { glyph } = label
  return { glyph: { ...glyph, x: image.x + glyph.x, y: image.y + glyph.y }, baseline: image.y + label.baseline }
}
