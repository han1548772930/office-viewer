import type { DocumentTablePositioning } from '../model/document-model'
import type { DocumentImageObstacle } from './document-image-layout'
import type { DocumentLayout, LayoutColumn, LayoutFlowLocation, LayoutPage, LayoutRect } from './document-layout-types'

export interface DocumentFloatingTablePlacement extends LayoutFlowLocation {
  tableId: string
  page: number
  obstacle: DocumentImageObstacle
  bottom: number
}

export type DocumentFloatingTablePlacements = ReadonlyMap<number, readonly DocumentFloatingTablePlacement[]>

export function sameDocumentFloatingTablePlacements(left: DocumentFloatingTablePlacements, right: DocumentFloatingTablePlacements): boolean {
  const equal = (a: number, b: number) => Math.abs(a - b) <= 1e-6
  if (left.size !== right.size) return false
  for (const [page, positions] of left) {
    const others = right.get(page)
    if (!others || others.length !== positions.length) return false
    if (!positions.every((position, index) => {
      const other = others[index]!, obstacle = position.obstacle, next = other.obstacle
      return position.tableId === other.tableId && position.sectionId === other.sectionId
        && position.sectionFragment === other.sectionFragment && position.column === other.column
        && equal(obstacle.x, next.x) && equal(obstacle.y, next.y)
        && equal(obstacle.width, next.width) && equal(obstacle.height, next.height) && equal(position.bottom, other.bottom)
    })) return false
  }
  return true
}

function anchored(axis: DocumentTablePositioning['horizontal' | 'vertical'], start: number, span: number, size: number, odd: boolean): number {
  if ('offset' in axis) return start + axis.offset
  if (axis.align === 'center') return start + (span - size) / 2
  const endsAtRight = axis.align === 'right' || axis.align === 'bottom' || axis.align === 'inside' && !odd || axis.align === 'outside' && odd
  return endsAtRight ? start + span - size : start
}

/** The physical page, its margin area and the current text column are distinct
 * coordinate spaces in ONLYOFFICE TableSettingsAdvanced PositionH/PositionV. */
export function documentFloatingTableOrigin(position: DocumentTablePositioning, page: LayoutPage, column: LayoutColumn,
  cursor: number, width: number, height: number, continuation: boolean): Pick<LayoutRect, 'x' | 'y'> {
  const odd = page.pageNumber % 2 !== 0
  const horizontal = position.horizontal.anchor === 'page' ? page : position.horizontal.anchor === 'margin' ? page.content : column
  const vertical = position.vertical.anchor === 'page' ? page : position.vertical.anchor === 'margin' ? page.content : { y: cursor, height: 0 }
  const x = anchored(position.horizontal, horizontal.x, horizontal.width, width, odd)
  const y = continuation ? cursor : anchored(position.vertical, vertical.y, vertical.height, height, odd)
  const minimumY = !continuation && position.vertical.anchor === 'page' ? page.y : column.y
  // Retain the complete table width. A table wider than the physical page
  // starts at the page edge with its source columns still individually editable.
  return { x: Math.max(page.x, Math.min(x, page.x + page.width - width)), y: Math.max(minimumY, y) }
}

export function documentFloatingTableObstacle(rect: LayoutRect, position: DocumentTablePositioning): DocumentImageObstacle {
  const { top, right, bottom, left } = position.distances
  return { x: rect.x - left, y: rect.y - top, width: rect.width + left + right, height: rect.height + top + bottom,
    wrappingStyle: 'wrapSquare', wrapSide: 'both', tableAllowOverlap: position.allowOverlap }
}

export function documentFloatingTableTop(rect: LayoutRect, position: DocumentTablePositioning,
  existing: readonly DocumentImageObstacle[]): number {
  const obstacle = documentFloatingTableObstacle(rect, position)
  // At least one previously overlapping table ends at each advance. Process in
  // vertical order so a new collision is found without scanning the page again.
  const collisions = existing.filter(other => other.tableAllowOverlap !== undefined
    && (!position.allowOverlap || !other.tableAllowOverlap)
    && other.x < obstacle.x + obstacle.width && other.x + other.width > obstacle.x)
    .sort((a, b) => a.y - b.y)
  let top = obstacle.y
  for (const other of collisions) {
    if (other.y >= top + obstacle.height) break
    if (other.y + other.height > top) top = other.y + other.height
  }
  return top + position.distances.top
}

function documentTableReferenceFrame(layout: DocumentLayout | undefined, tableId: string) {
  const fragment = layout?.tableFragments?.find(fragment => fragment.tableId === tableId && !fragment.repeatedHeader && !fragment.continuedBefore)
  const page = fragment && layout?.pages.find(page => page.index === fragment.page)
  return page && fragment ? { page, fragment } : undefined
}

export function documentFloatingTablePagePosition(layout: DocumentLayout | undefined, tableId: string): { x: number; y: number } | undefined {
  const frame = documentTableReferenceFrame(layout, tableId)
  return frame && { x: frame.fragment.x - frame.page.x, y: frame.fragment.y - frame.page.y }
}

export type DocumentTableAnchorOffsets = Partial<Record<DocumentTablePositioning['horizontal']['anchor'], Pick<LayoutRect, 'x' | 'y'>>>

export function documentTableAnchorOffsets(layout: DocumentLayout | undefined, tableId: string): DocumentTableAnchorOffsets | undefined {
  const frame = documentTableReferenceFrame(layout, tableId)
  if (!frame) return undefined
  const { page, fragment } = frame
  return {
    page: { x: fragment.x - page.x, y: fragment.y - page.y },
    margin: { x: fragment.x - page.content.x, y: fragment.y - page.content.y },
    text: fragment.textAnchorOffset,
  }
}
