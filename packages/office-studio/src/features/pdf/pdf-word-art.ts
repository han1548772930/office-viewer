import type { PdfAnnotationColor, PdfPoint } from './pdf-annotation-model.ts'
import { pdfStructuredRgb } from './pdf-structured-content.ts'
import geometry from './pdf-word-art-geometry.json'

export type PdfWordArtPreset = keyof typeof geometry.samples
export const PDF_WORD_ART_PRESETS = Object.freeze(Object.keys(geometry.samples) as PdfWordArtPreset[])

export interface PdfWordArtGradient {
  readonly endColor: PdfAnnotationColor
  readonly angle: number
}
export interface PdfWordArtOutline { readonly color: PdfAnnotationColor; readonly width: number }
export interface PdfWordArtShadow {
  readonly color: PdfAnnotationColor
  readonly opacity: number
  readonly distance: number
  readonly angle: number
}
export interface PdfWordArtGlow { readonly color: PdfAnnotationColor; readonly opacity: number; readonly radius: number }

/** The font, text and primary ink color belong to the owning PDF Text object. */
export interface PdfWordArtStyle {
  readonly preset: PdfWordArtPreset
  readonly strength: number
  readonly opacity: number
  readonly gradient: PdfWordArtGradient | null
  readonly outline: PdfWordArtOutline | null
  readonly shadow: PdfWordArtShadow | null
  readonly glow: PdfWordArtGlow | null
}

function record(value: unknown, fields: readonly string[]): boolean {
  return !!value && typeof value === 'object' && !Array.isArray(value) && Object.keys(value).every(key => fields.includes(key))
}

function bounded(value: number, maximum: number): number {
  if (!Number.isFinite(value) || value < 0 || value > maximum) throw new RangeError('Invalid PDF WordArt appearance value.')
  return value
}

function degrees(value: number): number {
  if (!Number.isFinite(value)) throw new RangeError('Invalid PDF WordArt angle.')
  return ((value % 360) + 360) % 360
}

export function normalizePdfWordArt(input: Partial<PdfWordArtStyle> = {}): PdfWordArtStyle {
  if (!record(input, ['preset', 'strength', 'opacity', 'gradient', 'outline', 'shadow', 'glow'])) throw new TypeError('Invalid PDF WordArt.')
  const { preset = 'textArchUp', strength = .8, opacity = 1, gradient = null, outline = null, shadow = null, glow = null } = input
  if (!PDF_WORD_ART_PRESETS.includes(preset)
    || gradient !== null && !record(gradient, ['endColor', 'angle'])
    || outline !== null && !record(outline, ['color', 'width'])
    || shadow !== null && !record(shadow, ['color', 'opacity', 'distance', 'angle'])
    || glow !== null && !record(glow, ['color', 'opacity', 'radius'])) throw new TypeError('Invalid PDF WordArt style.')
  return Object.freeze({
    preset, strength: bounded(strength, 1), opacity: bounded(opacity, 1),
    gradient: gradient && Object.freeze({ endColor: pdfStructuredRgb(gradient.endColor), angle: degrees(gradient.angle) }),
    outline: outline && Object.freeze({ color: pdfStructuredRgb(outline.color), width: bounded(outline.width, 72) }),
    shadow: shadow && Object.freeze({ color: pdfStructuredRgb(shadow.color), opacity: bounded(shadow.opacity, 1),
      distance: bounded(shadow.distance, 144), angle: degrees(shadow.angle) }),
    glow: glow && Object.freeze({ color: pdfStructuredRgb(glow.color), opacity: bounded(glow.opacity, 1), radius: bounded(glow.radius, 72) }),
  })
}

export function pdfWordArtPoint(style: Pick<PdfWordArtStyle, 'preset' | 'strength'>, x: number, y: number): PdfPoint {
  const rails = geometry.samples[style.preset]
  const offset = Math.max(0, Math.min(1, x)) * (rails.length - 1)
  const first = Math.min(rails.length - 2, Math.floor(offset)), fraction = offset - first
  const a = rails[first]!, b = rails[first + 1]!
  const track = (index: number) => a[index]! + (b[index]! - a[index]!) * fraction
  const pointX = track(0) + (track(2) - track(0)) * y
  const pointY = track(1) + (track(3) - track(1)) * y
  return [x + (pointX - x) * style.strength, y + (pointY - y) * style.strength]
}

const envelopes = new WeakMap<PdfWordArtStyle, readonly PdfPoint[]>()

function envelope(style: PdfWordArtStyle): readonly PdfPoint[] {
  const previous = envelopes.get(style)
  if (previous) return previous
  const length = geometry.samples[style.preset].length
  const top = Array.from({ length }, (_, index) => pdfWordArtPoint(style, index / (length - 1), 0))
  const bottom = Array.from({ length }, (_, index) => pdfWordArtPoint(style, 1 - index / (length - 1), 1))
  const polygon = [...top, ...bottom]
  envelopes.set(style, polygon)
  return polygon
}

/** Hit the authored warp envelope in the same author coordinates used by Rust. */
export function hitPdfWordArt(style: PdfWordArtStyle, point: PdfPoint, width: number, height: number, tolerance: number): boolean {
  const polygon = envelope(style)
  const [px, py] = point
  let inside = false
  for (let index = 0, tail = polygon.length - 1; index < polygon.length; tail = index++) {
    const [x1, y1] = polygon[tail]!, [x2, y2] = polygon[index]!
    if ((y1 > py) !== (y2 > py) && px < x1 + (x2 - x1) * (py - y1) / (y2 - y1)) inside = !inside
    const dx = (x2 - x1) * width, dy = (y2 - y1) * height
    const x = (px - x1) * width, y = (py - y1) * height
    const area = dx * dx + dy * dy
    const offset = area ? Math.max(0, Math.min(1, (x * dx + y * dy) / area)) : 0
    if (Math.hypot(x - offset * dx, y - offset * dy) <= tolerance) return true
  }
  return inside
}
