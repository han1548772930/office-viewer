import type { DrawCommand, RenderRect } from '../../../rendering/contracts'
import { drawingAffinePoint, multiplyDrawingAffine, type DrawingAffineMatrix } from '../../../domain/drawing-affine'
import type { LayoutGlyph } from '../layout/document-layout-types'
import { hasEastAsianLetters } from '../model/document-font'
import { documentBidiInvisible } from '../layout/document-bidi-line'
import type { DocumentGlyphRasterOwner } from './document-glyph-raster'

interface NativeTextGroup {
  text: string; x: number; y: number; font: string; color: string; direction: 'ltr' | 'rtl'
  href?: string | null; top: number; height: number; runId: string; end: number; left: number; right: number; expanded: boolean
}
/** Native fallback is painted as one logical directional string. Rust
 * outlines use individual glyph tiles with the same scene/clip ownership. */
export class DocumentTextScenePainter {
  private group?: NativeTextGroup
  private printedCluster?: { box: NonNullable<DrawCommand['printedRun']>; run: string; end: number; baseline: number; rtl: boolean }
  private readonly commands: DrawCommand[];
  private readonly options: {
    x(value: number): number; y(value: number): number; scale: number; clip: RenderRect; raster?: DocumentGlyphRasterOwner; printing?: boolean
    lineTurn?: DrawingAffineMatrix; rotateEastAsian?: boolean
  };
  constructor(commands: DrawCommand[], options: {
    x(value: number): number; y(value: number): number; scale: number; clip: RenderRect; raster?: DocumentGlyphRasterOwner; printing?: boolean
    lineTurn?: DrawingAffineMatrix; rotateEastAsian?: boolean
  }) {
    this.commands = commands; this.options = options;
    }
  flush(): void {
    this.printedCluster = undefined
    if (!this.group) return
    const { text, x, y, font, color, direction } = this.group
    this.commands.push({ kind: 'text', text, x, y, font, color, direction, baseline: 'alphabetic', clip: this.options.clip,
      ...(this.options.printing ? { printedRun: { text, href: this.group.href, x, y: this.group.top, width: (this.group.right - this.group.left) * this.options.scale, height: this.group.height } } : {}) })
    this.group = undefined
  }
  append(glyph: LayoutGlyph, baseline: number, color: string): void {
    const { x, y, scale, clip, raster } = this.options
    if (glyph.comb) {
      this.flush()
      const border = glyph.comb.border, strokeWidth = (border?.widthPt ?? 0.5) * 4 / 3 * scale
      const stroke = !border?.color || border.color === 'auto' ? color : '#' + border.color.replace(/^#/, '')
      for (const cell of glyph.comb.cells) {
        const localX = glyph.direction === 'rtl' ? glyph.width - cell.x - cell.width : cell.x
        const left = x(glyph.x + localX), top = y(glyph.y), width = cell.width * scale, height = glyph.height * scale
        // Draw commands turn with the line, but the backends clip in screen coordinates.
        const turn = this.options.lineTurn
        const a = turn ? drawingAffinePoint(turn, left, top) : { x: left, y: top }
        const b = turn ? drawingAffinePoint(turn, left + width, top + height) : { x: left + width, y: top + height }
        const x1 = Math.max(clip.x, Math.min(a.x, b.x)), y1 = Math.max(clip.y, Math.min(a.y, b.y))
        const x2 = Math.min(clip.x + clip.width, Math.max(a.x, b.x)), y2 = Math.min(clip.y + clip.height, Math.max(a.y, b.y))
        if (x2 <= x1 || y2 <= y1) continue
        const cellClip = { x: x1, y: y1, width: x2 - x1, height: y2 - y1 }
        if (border && border.style !== 'none' && strokeWidth > 0) {
          const dash = border.style === 'dashed' ? [strokeWidth * 3, strokeWidth * 2] : border.style === 'dotted' ? [strokeWidth, strokeWidth * 2] : undefined
          this.commands.push({ kind: 'rect', x: left, y: top, width, height, fill: 'transparent', stroke, strokeWidth, dash, clip })
          if (border.style === 'double' && width > strokeWidth * 4 && height > strokeWidth * 4) this.commands.push({ kind: 'rect',
            x: left + strokeWidth * 2, y: top + strokeWidth * 2, width: width - strokeWidth * 4, height: height - strokeWidth * 4,
            fill: 'transparent', stroke, strokeWidth, clip })
        }
        const painter = new DocumentTextScenePainter(this.commands, { ...this.options, clip: cellClip })
        const inkX = glyph.x + localX + cell.inkX - cell.x
        const cellColor = cell.glyph.run.color === glyph.run.color || cell.glyph.run.color === 'auto' ? color : cell.glyph.run.color
        const start = this.commands.length
        painter.append({ ...cell.glyph, x: inkX, y: glyph.y, height: glyph.height }, baseline, cellColor)
        painter.flush()
        if (this.options.rotateEastAsian && hasEastAsianLetters(cell.glyph.text)) {
          const cx = left + width / 2, cy = top + height / 2
          const rotation = { a: 0, b: -1, c: 1, d: 0, e: cx - cy, f: cx + cy }
          for (let index = start; index < this.commands.length; index++) {
            const command = this.commands[index]!
            command.matrix = command.matrix ? multiplyDrawingAffine(rotation, command.matrix) : rotation
          }
        }
      }
      return
    }
    const font = glyph.font.replace(/([\d.]+)px/u, (_whole, size: string) => `${Number(size) * scale}px`)
    const displayed = glyph.displayText ?? glyph.text
    // Keep hidden SHY inside a native directional group so joining/kerning on
    // either side is not broken merely by its zero-width source character.
    if (glyph.imageAtom || glyph.shapeAtom || glyph.chartAtom || glyph.latex || displayed !== '\u00ad' && documentBidiInvisible(displayed)) { this.flush(); return }
    if (glyph.shaped && !glyph.shaped.native) {
      if (this.group) this.flush()
      if (!raster) throw new Error('DOC_GLYPH_RASTER_MISSING: 字体塑形场景缺少字形纹理宿主。')
      const start = this.commands.length
      for (const path of glyph.shaped.paths) {
        const tile = raster.get(path.outline, color, scale)
        if (tile) this.commands.push({ kind: 'image', source: tile.canvas, ...(this.options.printing ? { printedGlyph: true } : {}),
          x: x(glyph.x + path.x + tile.bounds.x), y: y(baseline + path.y + tile.bounds.y),
          width: tile.bounds.width * scale, height: tile.bounds.height * scale, clip })
      }
      const first = this.commands[start]
      if (!this.options.printing) return
      // A space can have a logical advance with no outline. Attach it only to
      // the preceding run in this painter (one line and one clipping region).
      const previous = this.printedCluster, rtl = glyph.direction === 'rtl'
      const left = x(glyph.x), top = y(glyph.y), width = glyph.width * scale, height = glyph.height * scale
      this.printedCluster = undefined
      if (!first && displayed.trim()) return
      if (previous && previous.run === glyph.run.id && previous.end === glyph.offset && previous.baseline === baseline
        && previous.rtl === rtl && previous.box.href === glyph.run.href && previous.box.y === top && previous.box.height === height
        && Math.abs(rtl ? left + width - previous.box.x : previous.box.x + previous.box.width - left) < 1e-5) {
        previous.box.text += displayed
        previous.box.width += width
        if (rtl) previous.box.x = left
        previous.end = glyph.end
        this.printedCluster = previous
      } else if (first) {
        first.printedRun = { text: displayed, href: glyph.run.href, x: left, y: top, width, height }
        this.printedCluster = { box: first.printedRun, run: glyph.run.id, end: glyph.end, baseline, rtl }
      }
      return
    }
    this.printedCluster = undefined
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
    } else this.group = { text, x: x(left), y: y(baseline), font, color, direction, href: glyph.run.href, top: y(glyph.y), height: glyph.height * scale, runId: glyph.run.id, end: glyph.end, left, right, expanded }
  }
}
