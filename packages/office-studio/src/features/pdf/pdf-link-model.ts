import type { PdfPage } from './pdf-page-plan.ts'
import { normalizePdfDestination, type PdfDestination } from './pdf-destination.ts'

export type PdfLinkTarget = { kind: 'page'; pageId: string; destination?: PdfDestination } | { kind: 'uri'; url: string }
export type PdfNamedNavigation = 'first' | 'last' | 'previous' | 'next'
export type PdfLinkAction = PdfLinkTarget | { kind: 'named'; name: PdfNamedNavigation }
export interface PdfRectangle { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
export type PdfLinkBounds = readonly [left: number, bottom: number, right: number, top: number]

/** Four consecutive perimeter vertices, in the coordinate system of the associated rectangle. */
export type PdfLinkQuad = readonly [number, number, number, number, number, number, number, number]

export interface PdfPageLink {
  /** Native navigation is resolved against the current page order for target. */
  readonly navigation?: PdfNamedNavigation
  readonly id: string
  readonly rectangle: PdfRectangle
  /** Original placement reference for source annotations crossing the CropBox. */
  readonly crop?: { readonly original: PdfLinkBounds; readonly current: PdfLinkBounds; readonly full: PdfLinkBounds; readonly rotation: PdfPage['rotation'] }
  readonly quads?: readonly PdfLinkQuad[]
  readonly target: PdfLinkTarget
}

export interface PdfAuthoredLink {
  /** Geometry-only replacement. Resolve the native action against the current page order. */
  readonly preserveSourceTarget?: true
  readonly id: string
  readonly bounds: PdfLinkBounds
  readonly target: PdfLinkAction
}

export const MAX_AUTHORED_LINKS = 4000

export function isPdfLinkBounds(value: unknown): value is PdfLinkBounds {
  return Array.isArray(value) && value.length === 4
    && value.every(point => typeof point === 'number' && point >= 0 && point <= 1)
    && value[0] < value[2] && value[1] < value[3]
}

export function normalizedPdfUri(value: string, base?: string | null): string | null {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096 || /[\x00-\x1f\x7f]/u.test(value)) return null
  try {
    const url = new URL(value, base || undefined)
    if (url.href.length <= 4096 && ['https:', 'http:', 'mailto:', 'tel:'].includes(url.protocol)) return url.href
  } catch { /* A source link might have a missing or unsupported base URI. */ }
  return null
}

export function normalizePdfLinkTarget(value: PdfLinkTarget): PdfLinkTarget
export function normalizePdfLinkTarget(value: PdfLinkAction): PdfLinkAction
export function normalizePdfLinkTarget(value: PdfLinkAction): PdfLinkAction {
  if (value?.kind === 'named' && ['first', 'last', 'previous', 'next'].includes(value.name)) {
    return Object.freeze({ kind: 'named', name: value.name })
  }
  if (value?.kind === 'page' && typeof value.pageId === 'string' && value.pageId.trim() && value.pageId.length <= 1024) {
    return Object.freeze({ kind: 'page', pageId: value.pageId,
      ...(value.destination === undefined ? {} : { destination: normalizePdfDestination(value.destination) }) })
  }
  if (value?.kind === 'uri') {
    const url = normalizedPdfUri(value.url)
    if (url) return Object.freeze({ kind: 'uri', url })
  }
  throw new TypeError('Invalid PDF link destination.')
}

export function rotatedLinkRectangle([left, bottom, right, top]: PdfLinkBounds, rotation: PdfPage['rotation']): PdfRectangle {
  const width = right - left, height = top - bottom
  switch (rotation) {
    case 90: return { x: bottom, y: left, width: height, height: width }
    case 180: return { x: 1 - right, y: bottom, width, height }
    case 270: return { x: 1 - top, y: 1 - right, width: height, height: width }
    default: return { x: left, y: 1 - top, width, height }
  }
}

export function pdfLinkBounds(rectangle: PdfRectangle, rotation: PdfPage['rotation']): PdfLinkBounds {
  const { x, y, width, height } = rectangle
  if (![x, y, width, height].every(Number.isFinite) || x < 0 || y < 0 || width <= 0 || height <= 0
    || x + width > 1 + 1e-12 || y + height > 1 + 1e-12) {
    throw new RangeError('PDF link rectangle must lie within its page.')
  }
  const right = Math.min(1, x + width), bottom = Math.min(1, y + height)
  const bounds: PdfLinkBounds = rotation === 90 ? [y, x, bottom, right]
    : rotation === 180 ? [1 - right, y, 1 - x, bottom]
      : rotation === 270 ? [1 - bottom, 1 - right, 1 - y, 1 - x]
        : [x, 1 - bottom, right, 1 - y]
  if (!isPdfLinkBounds(bounds)) throw new RangeError('Invalid PDF link rectangle.')
  return Object.freeze(bounds)
}

export function isPdfLinkQuad(value: unknown): value is PdfLinkQuad {
  if (!Array.isArray(value) || value.length !== 8 || !value.every(Number.isFinite)) return false
  let winding = 0
  for (let i = 0; i < 8; i += 2) {
    const j = (i + 2) % 8, k = (i + 4) % 8
    const cross = (value[j] - value[i]) * (value[k + 1] - value[j + 1]) - (value[j + 1] - value[i + 1]) * (value[k] - value[j])
    const sign = Math.sign(cross)
    if (!Number.isFinite(cross) || !sign || winding && winding !== sign) return false
    winding = sign
  }
  return true
}

export function rotatedLinkQuad(quad: PdfLinkQuad, rotation: PdfPage['rotation']): PdfLinkQuad {
  const point = (x: number, y: number): [number, number] => rotation === 90 ? [y, x]
    : rotation === 180 ? [1 - x, y] : rotation === 270 ? [1 - y, 1 - x] : [x, 1 - y]
  return [...point(quad[0], quad[1]), ...point(quad[2], quad[3]), ...point(quad[4], quad[5]), ...point(quad[6], quad[7])]
}

export function hitPdfLink(link: PdfPageLink, point: { x: number; y: number }): boolean {
  const { x, y, width, height } = link.rectangle
  if (!(point.x >= x && point.x < x + width && point.y >= y && point.y < y + height)) return false
  if (!link.quads?.length) return true
  return link.quads.some(q => {
    let positive = false, negative = false
    for (let i = 0; i < 8; i += 2) {
      const j = (i + 2) % 8
      const cross = (q[j]! - q[i]!) * (point.y - q[i + 1]!) - (q[j + 1]! - q[i + 1]!) * (point.x - q[i]!)
      if (cross > 0) positive = true
      if (cross < 0) negative = true
      if (positive && negative) return false
    }
    return true
  })
}

/** PDF Annots order is back to front; gaps expose underlying annotations. */
export function pdfLinkAt(links: readonly PdfPageLink[] | undefined, point: { x: number; y: number }): PdfPageLink | undefined {
  if (!links) return
  for (let i = links.length - 1; i >= 0; i--) {
    const link = links[i]!
    if (hitPdfLink(link, point)) return link
  }
}


/** Links move as one rectangle and a set of disjoint hit areas. Keep the raw
 * quadrilateral ordering in the source PDF, rotating only the display copies. */
export function translatedPdfLinkGeometry(original: PdfLinkBounds, bounds: PdfLinkBounds, quads: readonly PdfLinkQuad[] | undefined,
  rotation: PdfPage['rotation'], unclipped?: PdfLinkBounds): Pick<PdfPageLink, 'rectangle' | 'quads' | 'crop'> {
  const dx = bounds[0] - original[0], dy = bounds[1] - original[1]
  if (!isPdfLinkBounds(bounds) || Math.abs(bounds[2] - original[2] - dx) > 1e-10 || Math.abs(bounds[3] - original[3] - dy) > 1e-10) {
    throw new RangeError('PDF link movement must preserve size.')
  }
  const visible: PdfLinkBounds = unclipped ? [Math.max(0, unclipped[0] + dx), Math.max(0, unclipped[1] + dy),
    Math.min(1, unclipped[2] + dx), Math.min(1, unclipped[3] + dy)] : bounds
  const rectangle = rotatedLinkRectangle(visible, rotation)
  const geometry = unclipped ? { rectangle, crop: { original: [...original] as PdfLinkBounds,
    current: [...bounds] as PdfLinkBounds, full: [...unclipped] as PdfLinkBounds, rotation } } : { rectangle }
  if (!quads?.length) return geometry
  const shifted = quads.map(q => rotatedLinkQuad([q[0] + dx, q[1] + dy, q[2] + dx, q[3] + dy,
    q[4] + dx, q[5] + dy, q[6] + dx, q[7] + dy], rotation))
  return { ...geometry, quads: shifted }
}

export function movePdfLinkRectangle(rectangle: PdfRectangle, dx: number, dy: number): PdfRectangle {
  const { x, y, width, height } = rectangle
  return { x: Math.max(0, Math.min(1 - width, x + dx)), y: Math.max(0, Math.min(1 - height, y + dy)), width, height }
}

/** Persist the translated original visible box. Its fixed size makes the native
 * displacement unambiguous even when moving exposes a previously cropped edge. */
export function pdfLinkPositionBounds(original: PdfLinkBounds, current: PdfLinkBounds, rotation: PdfPage['rotation'],
  position: Pick<PdfRectangle, 'x' | 'y'>, unclipped?: PdfLinkBounds): PdfLinkBounds {
  const anchor = rotatedLinkRectangle(current, rotation)
  if (!unclipped) return pdfLinkBounds({ ...anchor, x: position.x, y: position.y }, rotation)
  const before = rotatedLinkRectangle(original, rotation), full = rotatedLinkRectangle(unclipped, rotation)
  const visible = translatedPdfLinkGeometry(original, current, undefined, rotation, unclipped).rectangle
  pdfLinkBounds({ ...visible, x: position.x, y: position.y }, rotation)
  const x = Math.abs(position.x - visible.x) < 1e-12 ? anchor.x
    : Math.min(1 - anchor.width, position.x + Math.max(0, before.x - full.x))
  const y = Math.abs(position.y - visible.y) < 1e-12 ? anchor.y
    : Math.min(1 - anchor.height, position.y + Math.max(0, before.y - full.y))
  return pdfLinkBounds({ ...anchor, x, y }, rotation)
}

export function projectPdfLinkMove(link: PdfPageLink, dx: number, dy: number): PdfRectangle {
  const next = movePdfLinkRectangle(link.rectangle, dx, dy)
  if (!link.crop) return next
  const { original, current, full, rotation } = link.crop
  const anchor = pdfLinkPositionBounds(original, current, rotation, next, full)
  return translatedPdfLinkGeometry(original, anchor, undefined, rotation, full).rectangle
}
