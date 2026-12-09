import type { PdfPage } from './pdf-page-plan.ts'
import { normalizePdfDestination, type PdfDestination } from './pdf-destination.ts'

export type PdfLinkTarget = { kind: 'page'; pageId: string; destination?: PdfDestination } | { kind: 'uri'; url: string }
export interface PdfRectangle { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
export type PdfLinkBounds = readonly [left: number, bottom: number, right: number, top: number]

export interface PdfPageLink {
  readonly id: string
  readonly rectangle: PdfRectangle
  readonly target: PdfLinkTarget
}

export interface PdfAuthoredLink {
  readonly id: string
  readonly bounds: PdfLinkBounds
  readonly target: PdfLinkTarget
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

export function normalizePdfLinkTarget(value: PdfLinkTarget): PdfLinkTarget {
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
