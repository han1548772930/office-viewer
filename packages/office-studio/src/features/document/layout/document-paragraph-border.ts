import type { DocumentBlock } from '../../../domain/model'
import { documentHasSameParagraphBorders, documentParagraphBorderForField, documentParagraphBorderBands,
  type DocumentHorizontalLineBorder } from '../model/document-horizontal-line'
import { runText } from '../model/document-model'
import { isDocumentTextBlock } from '../model/document-structural-blocks'
import type { LayoutDivider, LayoutLine } from './document-layout-types'
import { documentBlockParagraphSpacing } from './document-paragraph-spacing'

type Border = DocumentHorizontalLineBorder | undefined
export interface DocumentParagraphBorderPlan {
  top?: DocumentHorizontalLineBorder
  bottom?: DocumentHorizontalLineBorder
  left?: DocumentHorizontalLineBorder
  right?: DocumentHorizontalLineBorder
  matchingPrevious: boolean
  matchingNext: boolean
  bottomSide: 'bottom' | 'between'
  traditional: boolean
  spaceBefore: number
  spaceAfter: number
  leading: number
  trailing: number
  /** After-text ink reservation; spacing itself is consumed by the caller. */
  tailRoom: number
}
const extent = (border: Border) => border ? documentParagraphBorderBands(border).reduce((sum, width) => sum + width, 0) : 0

/** Sibling adjacency is scoped to one body/cell/story/container, never flattened across hosts. */
export function documentParagraphBorderPlan(blocks: readonly DocumentBlock[], index: number, traditional = true, tableCellEnd = false): DocumentParagraphBorderPlan {
  const block = blocks[index]!, previous = blocks[index - 1], next = blocks[index + 1]
  const spacing = documentBlockParagraphSpacing(blocks, index, traditional, tableCellEnd)
  const matchingPrevious = !!previous && isDocumentTextBlock(previous) && documentHasSameParagraphBorders(previous, block)
  const matchingNext = !!next && isDocumentTextBlock(next) && documentHasSameParagraphBorders(block, next)
  const sourceTop = documentParagraphBorderForField(block, 'borderTop'), between = documentParagraphBorderForField(block, 'borderBetween')
  const top = matchingPrevious ? undefined : sourceTop
  const bottom = documentParagraphBorderForField(block, matchingNext ? 'borderBetween' : 'borderBottom')
  const leadingBorder = matchingPrevious ? between : top, leadingExtent = extent(leadingBorder), bottomExtent = extent(bottom)
  const trailing = traditional && bottomExtent > 0 ? bottom!.padding + bottomExtent : 0
  const afterClearance = bottomExtent > 0 ? bottom!.padding + (bottom!.nativeStyle === undefined ? bottomExtent / 2 : bottomExtent) : 0
  return { top, bottom, left: documentParagraphBorderForField(block, 'borderLeft'), right: documentParagraphBorderForField(block, 'borderRight'),
    matchingPrevious, matchingNext, bottomSide: matchingNext ? 'between' : 'bottom', traditional,
    spaceBefore: traditional ? spacing.spaceBefore : Math.max(spacing.spaceBefore, extent(sourceTop) > 0 ? sourceTop!.padding + extent(sourceTop) / 2 : 0),
    spaceAfter: traditional ? spacing.spaceAfter : Math.max(spacing.spaceAfter, bottomExtent > 0 ? bottom!.padding + bottomExtent / 2 : 0),
    leading: traditional && leadingExtent > 0 ? leadingBorder!.padding + (matchingPrevious ? 0 : leadingExtent) : 0,
    trailing, tailRoom: traditional ? trailing + (matchingNext && bottomExtent > 0 ? spacing.spaceAfter : 0) : afterClearance }
}

/** Relative frame coordinates survive all existing cell/story/page translations. */
export function bindDocumentParagraphBorderFrame(line: LayoutLine, left: number, width: number,
  geometry: { indent: number; firstIndent: number; rightIndent: number }, top?: number, bottom?: number): void {
  const inset = Math.min(geometry.indent, geometry.firstIndent)
  line.paragraphOriginXOffset = left - line.x
  line.paragraphBorderFrame = { xOffset: left + inset - line.x, width: Math.max(1, width - inset - geometry.rightIndent),
    ...(top === undefined ? {} : { topOffset: top - line.y }), ...(bottom === undefined ? {} : { bottomOffset: bottom - line.y }) }
}

/** The same physical rules feed body Canvas, nested cells/stories and print scenes. */
export function appendDocumentParagraphBorders(block: DocumentBlock, plan: DocumentParagraphBorderPlan,
  source: readonly LayoutLine[], dividers: LayoutDivider[], continued = false): void {
  if (!plan.top && !plan.bottom && !plan.left && !plan.right) return
  const rows: LayoutLine[] = []
  for (const line of source) {
    if (line.height <= 0 || (line.target.cellBlockId ?? line.target.blockId) !== block.id) continue
    const previous = rows.at(-1)
    if (previous?.rowKey && previous.rowKey === line.rowKey) continue
    rows.push(line)
  }
  const first = rows[0], last = rows.at(-1)
  if (!first || !last) return
  const sourceEnd = runText(block.runs).length
  const complete = source.some(line => line.height > 0 && (line.target.cellBlockId ?? line.target.blockId) === block.id && line.end === sourceEnd)
  const physicalFrame = (line: LayoutLine) => `${line.page}:${line.sectionFragment ?? ''}:${line.column ?? ''}`
  const bands = (border: Border, side: NonNullable<LayoutDivider['paragraphBorderSide']>, line: LayoutLine,
    startX: number, startY: number, endX: number, endY: number) => {
    if (!border) return
    const values = documentParagraphBorderBands(border), total = extent(border), vertical = side === 'left' || side === 'right'
    let offset = vertical ? (side === 'left' ? startX : endX) - total / 2 : side === 'top' ? startY - total : endY
    for (const [index, width] of values.entries()) {
      let center = offset + width / 2
      if (border.nativeStyle === undefined) center = vertical ? side === 'left' ? startX : endX : side === 'top' ? startY : endY
      if (index % 2 === 0 && (vertical ? endY > startY : endX > startX)) dividers.push({ blockId: block.id, paragraphBorderSide: side,
        x: vertical ? center : startX, y: vertical ? startY : center, width: vertical ? width : endX - startX,
        height: vertical ? endY - startY : width, ...(vertical ? { vertical: true } : {}), color: border.color, style: border.style,
        page: line.page, ...(line.sectionId === undefined ? {} : { sectionId: line.sectionId }),
        ...(line.sectionFragment === undefined ? {} : { sectionFragment: line.sectionFragment }),
        ...(line.column === undefined ? {} : { column: line.column }), ...(line.clip ? { clip: { ...line.clip } } : {}) })
      offset += width
    }
  }
  for (const [index, line] of rows.entries()) {
    const frame = line.paragraphBorderFrame, next = rows[index + 1], sameFrame = next && physicalFrame(next) === physicalFrame(line)
    const left = line.x + (frame?.xOffset ?? 0) - (plan.left?.padding ?? 0) - (plan.traditional ? 2 + extent(plan.left) / 2 : 0)
    const right = line.x + (frame?.xOffset ?? 0) + (frame?.width ?? line.width) + (plan.right?.padding ?? 0)
      + (plan.traditional ? 2 + extent(plan.right) / 2 : 0)
    const atStart = index === 0 && !continued && line.start === 0, atEnd = index === rows.length - 1 && complete
    const topY = line.y - (atStart ? plan.top?.padding ?? 0 : 0)
    const bottomY = line.y + line.height + (atEnd ? (plan.bottom?.padding ?? 0) + (plan.traditional && plan.bottomSide === 'between' ? plan.spaceAfter : 0) : 0)
    if (atStart) bands(plan.top, 'top', line, left, topY, right, bottomY)
    if (atEnd) bands(plan.bottom, plan.bottomSide, line, left, topY, right, bottomY)
    const startOffset = line.paragraphBorderContinuationOffset ?? 0
    let sideStart = atStart && plan.matchingPrevious ? line.y - plan.leading - plan.spaceBefore - startOffset : topY - startOffset
    let sideEnd = sameFrame ? next.y : atEnd && plan.matchingNext ? line.y + line.height + plan.trailing + plan.spaceAfter : bottomY
    if (frame?.topOffset !== undefined) sideStart = Math.max(sideStart, line.y + frame.topOffset)
    if (frame?.bottomOffset !== undefined) sideEnd = Math.min(sideEnd, line.y + frame.bottomOffset)
    bands(plan.left, 'left', line, left, sideStart, right, sideEnd)
    bands(plan.right, 'right', line, left, sideStart, right, sideEnd)
  }
}
