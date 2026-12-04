import type { DrawCommand, RenderRect } from '../../../rendering/contracts'
import type { LayoutGlyph } from '../layout/document-layout-types'
import { documentBidiInvisible } from '../layout/document-bidi-line'
import type { DocumentGlyphRasterOwner } from './document-glyph-raster'

interface NativeTextGroup {
  text: string; x: number; y: number; font: string; color: string; direction: 'ltr' | 'rtl'
  runId: string; end: number; left: number; right: number; expanded: boolean
}
/** Native fallback is painted as one logical directional string. Rust
 * outlines use individual glyph tiles with the same scene/clip ownership. */
export class DocumentTextScenePainter {
  private group?: NativeTextGroup
  private readonly commands: DrawCommand[];
  private readonly options: {
    x(value: number): number; y(value: number): number; scale: number; clip: RenderRect; raster?: DocumentGlyphRasterOwner
  };
  constructor(commands: DrawCommand[], options: {
    x(value: number): number; y(value: number): number; scale: number; clip: RenderRect; raster?: DocumentGlyphRasterOwner
  }) {
    this.commands = commands; this.options = options;
    }
  flush(): void {
    if (!this.group) return
    const { text, x, y, font, color, direction } = this.group
    this.commands.push({ kind: 'text', text, x, y, font, color, direction, baseline: 'alphabetic', clip: this.options.clip })
    this.group = undefined
  }
  append(glyph: LayoutGlyph, baseline: number, color: string): void {
    const { x, y, scale, clip, raster } = this.options
    const font = glyph.font.replace(/([\d.]+)px/u, (_whole, size: string) => `${Number(size) * scale}px`)
    const displayed = glyph.displayText ?? glyph.text
    // Keep hidden SHY inside a native directional group so joining/kerning on
    // either side is not broken merely by its zero-width source character.
    if (glyph.imageAtom || glyph.shapeAtom || glyph.chartAtom || glyph.latex || displayed !== '\u00ad' && documentBidiInvisible(displayed)) { this.flush(); return }
    if (glyph.shaped && !glyph.shaped.native) {
      this.flush()
      if (!raster) throw new Error('DOC_GLYPH_RASTER_MISSING: 字体塑形场景缺少字形纹理宿主。')
      for (const path of glyph.shaped.paths) {
        const tile = raster.get(path.outline, color, scale)
        if (tile) this.commands.push({ kind: 'image', source: tile.canvas,
          x: x(glyph.x + path.x + tile.bounds.x), y: y(baseline + path.y + tile.bounds.y),
          width: tile.bounds.width * scale, height: tile.bounds.height * scale, clip })
      }
      return
    }
    if (glyph.tab) {
      this.flush()
      if (glyph.tab.leaderText) this.commands.push({ kind: 'text', x: x(glyph.x), y: y(baseline), text: glyph.tab.leaderText,
        font, color, direction: 'ltr', maxWidth: glyph.width * scale, baseline: 'alphabetic', clip })
      return
    }
    const text = displayed === '\t' ? '    ' : displayed
    if (!text) { this.flush(); return }
    const direction = glyph.direction ?? 'ltr', left = glyph.x, right = glyph.x + glyph.width,
      expanded = glyph.naturalWidth !== undefined && Math.abs(glyph.naturalWidth - glyph.width) > 1e-6,
      previous = this.group, adjacent = previous && Math.abs(direction === 'rtl' ? right - previous.left : left - previous.right) < 1e-5
    if (previous && (!adjacent || previous.expanded || expanded || previous.runId !== glyph.run.id || previous.end !== glyph.offset
      || previous.font !== font || previous.color !== color || previous.direction !== direction || previous.y !== y(baseline))) this.flush()
    if (this.group) {
      this.group.text += text; this.group.end = glyph.end; this.group.left = Math.min(this.group.left, left); this.group.right = Math.max(this.group.right, right)
      this.group.x = x(this.group.left); this.group.expanded = expanded
    } else this.group = { text, x: x(left), y: y(baseline), font, color, direction, runId: glyph.run.id, end: glyph.end, left, right, expanded }
  }
}
