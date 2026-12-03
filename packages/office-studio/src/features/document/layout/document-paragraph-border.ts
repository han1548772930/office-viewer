import type { DocumentBlock } from '../../../domain/model'
import { documentParagraphBottomBorder, documentParagraphBorderBands } from '../model/document-horizontal-line'
import { runText } from '../model/document-model'
import type { LayoutDivider, LayoutLine } from './document-layout-types'

/** Derive the bottom rule from the final source line, including its physical cell/story clipping. */
export function appendDocumentParagraphBottomBorder(block: DocumentBlock, last: LayoutLine | undefined, dividers: LayoutDivider[],
  bounds: { x: number; width: number }): number {
  const border = documentParagraphBottomBorder(block)
  if (!border || border.width <= 0 || !last || (last.target.cellBlockId ?? last.target.blockId) !== block.id
    || last.end !== runText(block.runs).length) return 0
  const bands = documentParagraphBorderBands(border)
  let extent = 0
  for (const [index, width] of bands.entries()) {
    if (index % 2 === 0) dividers.push({ blockId: block.id, x: bounds.x,
      y: last.y + last.height + border.padding + extent + width / 2, width: bounds.width, height: width, color: border.color, style: border.style,
      page: last.page, ...(last.sectionId === undefined ? {} : { sectionId: last.sectionId }),
      ...(last.sectionFragment === undefined ? {} : { sectionFragment: last.sectionFragment }),
      ...(last.column === undefined ? {} : { column: last.column }), ...(last.clip ? { clip: { ...last.clip } } : {}) })
    extent += width
  }
  return bands.length ? border.padding + extent : 0
}
