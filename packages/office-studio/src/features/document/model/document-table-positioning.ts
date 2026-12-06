import type { DocumentTablePositioning, DocumentTableStyle } from './document-model'

const anchors = ['text', 'margin', 'page']
const horizontalAlignments = ['left', 'center', 'right', 'inside', 'outside']
const verticalAlignments = ['top', 'center', 'bottom', 'inside', 'outside']
const sides = ['top', 'right', 'bottom', 'left'] as const
const maxPosition = 2_147_483_647 / 15

function record(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value)
}

function finitePosition(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && Math.abs(value) <= maxPosition
}

function axis(value: unknown, alignments: readonly string[]): boolean {
  return record(value) && typeof value.anchor === 'string' && anchors.includes(value.anchor)
    && (typeof value.align === 'string' && alignments.includes(value.align) && value.offset === undefined
      || value.align === undefined && finitePosition(value.offset))
}

export function assertDocumentTablePositioning(value: unknown): asserts value is DocumentTablePositioning {
  if (!record(value) || !axis(value.horizontal, horizontalAlignments) || !axis(value.vertical, verticalAlignments)
    || typeof value.allowOverlap !== 'boolean' || !record(value.distances)) {
    throw new TypeError('表格环绕或定位设置无效')
  }
  const distances = value.distances
  if (!sides.every(side => {
    const distance = distances[side]
    return finitePosition(distance) && distance >= 0
  })) throw new RangeError('表格与文字的距离必须为非负 CSS px')
}

export function copyDocumentTablePositioning(value: DocumentTablePositioning): DocumentTablePositioning {
  return { horizontal: { ...value.horizontal }, vertical: { ...value.vertical },
    distances: { ...value.distances }, allowOverlap: value.allowOverlap }
}

export function moveDocumentTablePositioning(value: DocumentTablePositioning, deltaX: number, deltaY: number,
  pagePosition?: { x: number; y: number }): DocumentTablePositioning {
  function moveAxis<T extends DocumentTablePositioning['horizontal' | 'vertical']>(axis: T, delta: number, onPage?: number) {
    if (!delta) return axis
    if ('offset' in axis) return { anchor: axis.anchor, offset: axis.offset + delta }
    if (onPage === undefined) throw new RangeError('移动对齐定位的表格前需要当前分页位置')
    return { anchor: 'page' as const, offset: onPage + delta }
  }
  const position = { ...value, horizontal: moveAxis(value.horizontal, deltaX, pagePosition?.x),
    vertical: moveAxis(value.vertical, deltaY, pagePosition?.y) }
  assertDocumentTablePositioning(position)
  return copyDocumentTablePositioning(position)
}

/** Legacy snapshots used table indent and a nonzero offset to request a
 * text-anchored floating table. Preserve that public input and upgrade it when
 * the caller edits the full positioning properties. */
export function defaultDocumentTablePositioning(style?: DocumentTableStyle): DocumentTablePositioning {
  return { horizontal: { anchor: 'text', offset: style?.indent ?? 0 },
    vertical: { anchor: 'text', offset: style?.offsetY ?? 0 },
    distances: { top: 0, right: 0, bottom: 0, left: 0 }, allowOverlap: true }
}
