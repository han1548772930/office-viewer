import type { LayoutGlyph } from './document-layout-types'

/** Keep selection, decorations and caret advances on the logical cell. Only
 * the ink passed to the text scene is shifted for a centered character grid. */
export function documentGridInkGlyph(glyph: LayoutGlyph): LayoutGlyph {
  if (glyph.gridInkWidth === undefined || glyph.comb) return glyph
  return { ...glyph, x: glyph.x + (glyph.gridInkOffset ?? 0), width: glyph.gridInkWidth,
    naturalWidth: glyph.width }
}
