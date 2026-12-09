import { sheetTextGraphemes, type SheetTextMeasure } from '../../features/sheet-workbench/sheet-cell-text-layout.ts'
import type { RenderRect, TextCommand } from '../contracts'

let context: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null | undefined
function textContext(): typeof context {
  if (context === undefined) context = typeof OffscreenCanvas !== 'undefined'
    ? new OffscreenCanvas(1, 1).getContext('2d')
    : typeof document !== 'undefined' ? document.createElement('canvas').getContext('2d') : null
  return context
}

/** Canvas2D text metrics also feed the WebGPU scene; the fallback is used before a canvas is available. */
export const measureSpreadsheetText: SheetTextMeasure = (text, font) => {
  const measure = textContext()
  if (measure) {
    measure.font = font
    const width = measure.measureText(text).width
    if (Number.isFinite(width)) return Math.max(0, width)
  }
  const size = Number(/([\d.]+)px/u.exec(font)?.[1] ?? 14.667)
  return sheetTextGraphemes(text).reduce((width, glyph) => width + size * (/^\s+$/u.test(glyph.text) ? 0.3
    : /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Extended_Pictographic}]/u.test(glyph.text) ? 1 : 0.55), 0)
}

/** Local unrotated ink bounds use the same Canvas TextMetrics as webgpu.ts.
 * Text is horizontally fitted to maxWidth before rotation by both renderers.
 * The no-Canvas path is an explicit approximation for server-side preparation. */
export function measureCanvasTextBounds(command: Pick<TextCommand, 'text' | 'font' | 'x' | 'y' | 'align' | 'baseline' | 'direction' | 'maxWidth'>): RenderRect {
  const measure = textContext(), baseline = command.baseline ?? 'alphabetic', direction = command.direction ?? 'ltr', align = command.align ?? 'left'
  let advance = measureSpreadsheetText(command.text, command.font), left = 0, right = advance,
    size = Number(/([\d.]+)px/u.exec(command.font)?.[1] ?? 14.667),
    top = baseline === 'top' ? 0 : baseline === 'middle' ? -size / 2 : baseline === 'bottom' ? -size : -size * .8,
    bottom = top + size
  if (measure) {
    const previousDirection = measure.direction, previousAlign = measure.textAlign, previousBaseline = measure.textBaseline
    measure.font = command.font; measure.direction = direction; measure.textAlign = 'left'; measure.textBaseline = baseline
    const metrics = measure.measureText(command.text)
    measure.direction = previousDirection; measure.textAlign = previousAlign; measure.textBaseline = previousBaseline
    if (Number.isFinite(metrics.width)) advance = Math.max(0, metrics.width)
    if ([metrics.actualBoundingBoxLeft, metrics.actualBoundingBoxRight, metrics.actualBoundingBoxAscent, metrics.actualBoundingBoxDescent].every(Number.isFinite)) {
      left = -metrics.actualBoundingBoxLeft; right = metrics.actualBoundingBoxRight
      top = -metrics.actualBoundingBoxAscent; bottom = metrics.actualBoundingBoxDescent
    }
  }
  const fitted = Math.max(0, Math.min(advance, command.maxWidth ?? Infinity)), scale = advance > 0 ? fitted / advance : 1,
    anchor = command.x - (align === 'center' ? fitted / 2 : align === 'right' ? fitted : 0)
  return { x: anchor + left * scale, y: command.y + top, width: Math.max(0, (right - left) * scale), height: Math.max(0, bottom - top) }
}
