import { DRAWING_AFFINE_IDENTITY, drawingAffineBounds, drawingAffinePoint, invertDrawingAffine,
  multiplyDrawingAffine, type DrawingAffineGeometry, type DrawingAffineMatrix } from '../../domain/drawing-affine'

export const OFFICE_EMBEDDING_BOUNDARY_ATTRIBUTE = 'data-office-embedding-boundary'

/** The current editor handles its own events even when it is inside an outer
 * embedding. Only boundaries contained by this editor belong to a child. */
export function officeEmbedHasInnerBoundary(root: HTMLElement | null | undefined,
  target: EventTarget | null | undefined): boolean {
  if (!root || !target || typeof Node === 'undefined' || !(target instanceof Node)) return false
  const element = target instanceof Element ? target : target.parentElement
  const boundary = element?.closest(`[${OFFICE_EMBEDDING_BOUNDARY_ATTRIBUTE}]`)
  return !!boundary && boundary !== root && root.contains(boundary)
}

/** Recover the transformed border-box origin from its axis-aligned bounds.
 * Dividing the bounds by a scale loses the origin after rotation or shear. */
export function officeEmbedClientFrame(bounds: { left: number; top: number },
  size: { width: number; height: number }, linear: DrawingAffineMatrix): DrawingAffineGeometry {
  if (![bounds.left, bounds.top, size.width, size.height, linear.a, linear.b, linear.c, linear.d].every(Number.isFinite)
    || size.width < 0 || size.height < 0) throw new RangeError('嵌入画布坐标无效。')
  const matrix = { ...linear, e: 0, f: 0 }
  invertDrawingAffine(matrix)
  const projected = drawingAffineBounds({ ...size, matrix })
  return { ...size, matrix: { ...matrix, e: bounds.left - projected.left, f: bounds.top - projected.top } }
}

export function officeEmbedPointInClientFrame(frame: DrawingAffineGeometry,
  position: { x: number; y: number }): { x: number; y: number } {
  return drawingAffinePoint(invertDrawingAffine(frame.matrix), position.x, position.y)
}

function cssNumber(value: string, fallback = 1): number {
  if (!value || value === 'normal' || value === 'none') return fallback
  const number = Number.parseFloat(value)
  return Number.isFinite(number) ? number / (value.endsWith('%') ? 100 : 1) : fallback
}

function borderBox(element: HTMLElement, style: CSSStyleDeclaration): { width: number; height: number } {
  const dimension = (axis: 'width' | 'height', fallback: number): number => {
    const value = Number.parseFloat(style[axis])
    if (!Number.isFinite(value)) return fallback
    if (style.boxSizing === 'border-box') return value
    return value + (axis === 'width'
      ? cssNumber(style.paddingLeft, 0) + cssNumber(style.paddingRight, 0) + cssNumber(style.borderLeftWidth, 0) + cssNumber(style.borderRightWidth, 0)
      : cssNumber(style.paddingTop, 0) + cssNumber(style.paddingBottom, 0) + cssNumber(style.borderTopWidth, 0) + cssNumber(style.borderBottomWidth, 0))
  }
  return { width: dimension('width', element.offsetWidth), height: dimension('height', element.offsetHeight) }
}

/** This is the DOM adapter for the retained 2D affine drawing contract.
 * CSS translations, transform origins, layout offsets and ancestor scrolling
 * are recovered from the final bounds; their linear transforms compose here. */
export function officeEmbedElementClientFrame(element: HTMLElement): DrawingAffineGeometry {
  const view = element.ownerDocument.defaultView
  if (!view) throw new Error('嵌入画布宿主已释放。')
  const size = borderBox(element, view.getComputedStyle(element))
  let linear: DrawingAffineMatrix = { ...DRAWING_AFFINE_IDENTITY }
  for (let current: HTMLElement | null = element; current; current = current.parentElement) {
    const style = view.getComputedStyle(current)
    let transform: DrawingAffineMatrix = { ...DRAWING_AFFINE_IDENTITY }
    if (style.transform && style.transform !== 'none') {
      const matrix = new DOMMatrixReadOnly(style.transform)
      if (matrix.m13 !== 0 || matrix.m14 !== 0 || matrix.m23 !== 0 || matrix.m24 !== 0
        || matrix.m31 !== 0 || matrix.m32 !== 0 || matrix.m34 !== 0 || matrix.m43 !== 0 || matrix.m44 !== 1) {
        throw new RangeError('嵌入画布要求二维仿射变换。')
      }
      transform = { a: matrix.a, b: matrix.b, c: matrix.c, d: matrix.d, e: 0, f: 0 }
    }
    const scale = style.scale && style.scale !== 'none' ? style.scale.trim().split(/\s+/u) : []
    const scaleMatrix = { a: cssNumber(scale[0] ?? ''), b: 0, c: 0, d: cssNumber(scale[1] ?? scale[0] ?? ''), e: 0, f: 0 }
    let rotate: DrawingAffineMatrix = { ...DRAWING_AFFINE_IDENTITY }
    if (style.rotate && style.rotate !== 'none') {
      const parts = style.rotate.trim().split(/\s+/u)
      if (parts.length !== 1 && !(parts.length === 2 && parts[0] === 'z')
        && !(parts.length === 4 && parts[0] === '0' && parts[1] === '0' && parts[2] === '1')) {
        throw new RangeError('嵌入画布要求二维旋转。')
      }
      const angle = new DOMMatrixReadOnly(`rotate(${parts.at(-1)})`)
      rotate = { a: angle.a, b: angle.b, c: angle.c, d: angle.d, e: 0, f: 0 }
    }
    const zoom = cssNumber(style.getPropertyValue('zoom'))
    const own = multiplyDrawingAffine({ a: zoom, b: 0, c: 0, d: zoom, e: 0, f: 0 },
      multiplyDrawingAffine(rotate, multiplyDrawingAffine(scaleMatrix, transform)))
    linear = multiplyDrawingAffine(own, linear)
  }
  return officeEmbedClientFrame(element.getBoundingClientRect(), size, linear)
}

export function officeEmbedClientPoint(element: HTMLElement, clientX: number, clientY: number): { x: number; y: number } {
  return officeEmbedPointInClientFrame(officeEmbedElementClientFrame(element), { x: clientX, y: clientY })
}

/** Canvas mirrors borrow actual painted buffers, with the source's full local
 * transform. They never derive coordinates by dividing an axis-aligned BCR. */
export function officeEmbedCanvasLocalFrame(canvas: HTMLCanvasElement, host: HTMLElement): DrawingAffineGeometry {
  const source = officeEmbedElementClientFrame(canvas), owner = officeEmbedElementClientFrame(host)
  return { width: source.width, height: source.height,
    matrix: multiplyDrawingAffine(invertDrawingAffine(owner.matrix), source.matrix) }
}
