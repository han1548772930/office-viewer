import type { PdfPage } from './pdf-page-plan.ts'

/** Coordinates relative to the unrotated visible page box; top increases upwards.
 * Null XYZ components retain the current position or zoom. Zoom is a ratio.
 */
export type PdfPaintDestination =
  | { readonly kind: 'fit-bounds' }
  | { readonly kind: 'fit-bounds-width'; readonly top: number | null }
  | { readonly kind: 'fit-bounds-height'; readonly left: number | null }

export type PdfDestination =
  | PdfPaintDestination
  | { readonly kind: 'xyz'; readonly left: number | null; readonly top: number | null; readonly zoom: number | null }
  | { readonly kind: 'fit' }
  | { readonly kind: 'fit-width'; readonly top: number | null }
  | { readonly kind: 'fit-height'; readonly left: number | null }
  | { readonly kind: 'fit-rectangle'; readonly bounds: readonly [number, number, number, number] }

export function normalizePdfDestination(value: unknown): PdfDestination {
  if (!value || typeof value !== 'object' || !('kind' in value)) throw new TypeError('Invalid PDF destination.')
  const source = value as Record<string, unknown>
  const coordinate = (value: unknown): value is number | null => value === null || typeof value === 'number' && Number.isFinite(value)
  if (source.kind === 'fit-bounds') return Object.freeze({ kind: 'fit-bounds' })
  if (source.kind === 'fit-bounds-width' && coordinate(source.top)) return Object.freeze({ kind: 'fit-bounds-width', top: source.top })
  if (source.kind === 'fit-bounds-height' && coordinate(source.left)) return Object.freeze({ kind: 'fit-bounds-height', left: source.left })
  if (source.kind === 'fit') return Object.freeze({ kind: 'fit' })
  if (source.kind === 'xyz' && coordinate(source.left) && coordinate(source.top) && coordinate(source.zoom)
    && (source.zoom === null || source.zoom >= 0)) {
    return Object.freeze({ kind: 'xyz', left: source.left, top: source.top, zoom: source.zoom || null })
  }
  if (source.kind === 'fit-width' && coordinate(source.top)) return Object.freeze({ kind: 'fit-width', top: source.top })
  if (source.kind === 'fit-height' && coordinate(source.left)) return Object.freeze({ kind: 'fit-height', left: source.left })
  if (source.kind === 'fit-rectangle' && Array.isArray(source.bounds) && source.bounds.length === 4
    && Array.from(source.bounds).every(value => typeof value === 'number' && Number.isFinite(value))
    && source.bounds[0] < source.bounds[2] && source.bounds[1] < source.bounds[3]
    && Number.isFinite(source.bounds[2] - source.bounds[0]) && Number.isFinite(source.bounds[3] - source.bounds[1])) {
    return Object.freeze({ kind: 'fit-rectangle', bounds: Object.freeze([...source.bounds]) as readonly [number, number, number, number] })
  }
  throw new TypeError('Invalid PDF destination.')
}

/** Convert optional PDF axes without inventing values for null coordinates. */
function displayedPoint(left: number | null, top: number | null, rotation: PdfPage['rotation']) {
  const inverse = (value: number | null) => value === null ? null : 1 - value
  switch (rotation) {
    case 90: return { x: top, y: left }
    case 180: return { x: inverse(left), y: top }
    case 270: return { x: inverse(top), y: inverse(left) }
    default: return { x: left, y: inverse(top) }
  }
}

export function isPaintDestination(destination: PdfDestination): destination is PdfPaintDestination {
  return destination.kind === 'fit-bounds' || destination.kind === 'fit-bounds-width' || destination.kind === 'fit-bounds-height'
}

type PaintBox = readonly [number, number, number, number]

/** Produce an ephemeral view request. Durable page geometry remains unchanged. */
export function pdfDestinationView(destination: PdfDestination, page: PdfPage, viewport: { width: number; height: number }, padding: number, paint?: PaintBox) {
  const rotated = page.rotation % 180 !== 0
  const width = rotated ? page.height : page.width, height = rotated ? page.width : page.height
  const availableWidth = Math.max(1, viewport.width - padding * 2), availableHeight = Math.max(1, viewport.height - padding * 2)
  const clampZoom = (scale: number) => Math.max(10, Math.min(400, scale * 75))
  if (isPaintDestination(destination)) {
    if (!Array.isArray(paint) || paint.length !== 4 || !Array.from(paint).every(value => Number.isFinite(value) && value >= 0 && value <= 1)
      || paint[0] >= paint[2] || paint[1] >= paint[3]) throw new TypeError('A valid painted page extent is required.')
    const [x, y, right, bottom] = paint
    const fitX = availableWidth / ((right - x) * width), fitY = availableHeight / ((bottom - y) * height)
    if (destination.kind === 'fit-bounds') return { x, y, zoom: clampZoom(Math.min(fitX, fitY)) }
    if (destination.kind === 'fit-bounds-width') {
      const point = displayedPoint(null, destination.top, page.rotation)
      return { x: rotated ? point.x : x, y: rotated ? y : point.y, zoom: clampZoom(rotated ? fitY : fitX) }
    }
    const point = displayedPoint(destination.left, null, page.rotation)
    return { x: rotated ? x : point.x, y: rotated ? point.y : y, zoom: clampZoom(rotated ? fitX : fitY) }
  }
  if (destination.kind === 'xyz') return { ...displayedPoint(destination.left, destination.top, page.rotation),
    zoom: destination.zoom === null ? undefined : Math.max(10, Math.min(400, destination.zoom * 100)) }
  if (destination.kind === 'fit') return { x: 0, y: 0, zoom: clampZoom(Math.min(availableWidth / width, availableHeight / height)) }
  if (destination.kind === 'fit-width') {
    const point = displayedPoint(null, destination.top, page.rotation)
    return { x: rotated ? point.x : 0, y: rotated ? 0 : point.y,
      zoom: clampZoom(rotated ? availableHeight / height : availableWidth / width) }
  }
  if (destination.kind === 'fit-height') {
    const point = displayedPoint(destination.left, null, page.rotation)
    return { x: rotated ? 0 : point.x, y: rotated ? point.y : 0,
      zoom: clampZoom(rotated ? availableWidth / width : availableHeight / height) }
  }
  const [left, bottom, right, top] = destination.bounds
  const first = displayedPoint(left, top, page.rotation), last = displayedPoint(right, bottom, page.rotation)
  const x = Math.min(first.x!, last.x!), y = Math.min(first.y!, last.y!)
  return { x, y, zoom: clampZoom(Math.min(availableWidth / (Math.abs(first.x! - last.x!) * width),
    availableHeight / (Math.abs(first.y! - last.y!) * height))) }
}

/** After actual zoom/layout, center the fitted region in any surplus viewport space. */
export function pdfFitSurplus(destination: PdfDestination, rotation: PdfPage['rotation'],
  paper: { width: number; height: number }, viewport: { width: number; height: number }, padding: number, paint?: PaintBox) {
  let width = paper.width, height = paper.height
  if (destination.kind === 'fit-bounds' && paint) {
    width *= paint[2] - paint[0]
    height *= paint[3] - paint[1]
  } else if (destination.kind === 'fit-rectangle') {
    const [left, bottom, right, top] = destination.bounds
    width *= rotation % 180 ? top - bottom : right - left
    height *= rotation % 180 ? right - left : top - bottom
  } else if (destination.kind !== 'fit') return { x: 0, y: 0 }
  return { x: Math.max(0, viewport.width - 2 * padding - width) / 2, y: Math.max(0, viewport.height - 2 * padding - height) / 2 }
}
