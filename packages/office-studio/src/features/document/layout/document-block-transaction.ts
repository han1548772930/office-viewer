import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock } from '../../../domain/model'
import { documentBlockChildContainers, isDocumentStructuredBlock, isDocumentTextBlock } from '../model/document-structural-blocks'
import type { DocumentSectionFlow } from './document-section-flow'

export interface DocumentBlockTransactionRange { start: number; end: number; replayable: boolean }
const paragraph = (block: DocumentBlock | undefined): boolean => !!block && isDocumentTextBlock(block) && !isDocumentStructuredBlock(block)
const boundary = (block: DocumentBlock): boolean => block.type === DocBlockType.PageBreak || block.type === DocBlockType.ColumnBreak || block.type === DocBlockType.SectionBreak

/** A section callback/balancer may edit earlier geometry outside this append
 * range. Keep it outside the transaction even when nested in a container. */
function hasSectionBoundary(block: DocumentBlock, depth = 0): boolean {
  if (depth > 64) throw new RangeError('文档结构嵌套超过 64 层。')
  return block.type === DocBlockType.SectionBreak || documentBlockChildContainers(block).some(children => children.some(child => hasSectionBoundary(child, depth + 1)))
}

/** Retain original array indices so border adjacency, numbering, continuations
 * and end insets do not change when a complete keep chain is replayed. Tables
 * and structures are indivisible transaction sources, not indivisible pages. */
export function* documentBlockTransactionRanges(blocks: readonly DocumentBlock[], flow: DocumentSectionFlow): Generator<DocumentBlockTransactionRange> {
  for (let start = 0; start < blocks.length;) {
    let end = start + 1
    while (end < blocks.length && flow.paginationEnabled && paragraph(blocks[end - 1])
      && flow.paragraphPagination(blocks[end - 1]!.style).keepNext) {
      const next = blocks[end]!
      if (next.type === DocBlockType.Table) { end++; break }
      if (!paragraph(next) || flow.paragraphPagination(next.style).pageBreakBefore) break
      end++
    }
    yield { start, end, replayable: !boundary(blocks[start]!) && !blocks.slice(start, end).some(block => hasSectionBoundary(block)) }
    start = end
  }
}

/** Later groups can reveal destinations consulted by earlier source groups.
 * Share one append checkpoint up to the next explicit or nested boundary.
 * This merges rollback ownership, never keep-together pagination semantics. */
export function* documentBlockTransactionSegments(blocks: readonly DocumentBlock[], flow: DocumentSectionFlow,
  managedSections = false): Generator<DocumentBlockTransactionRange> {
  if (managedSections) {
    if (blocks.length) yield { start: 0, end: blocks.length, replayable: true }
    return
  }
  let pending: DocumentBlockTransactionRange | undefined
  for (const range of documentBlockTransactionRanges(blocks, flow)) {
    if (range.replayable) {
      if (pending) pending.end = range.end
      else pending = { ...range }
    } else {
      if (pending) { yield pending; pending = undefined }
      yield range
    }
  }
  if (pending) yield pending
}
