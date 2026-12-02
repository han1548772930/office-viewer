import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { createParagraph } from '../model/document-model'
import { documentBlockChildContainers, isDocumentTextBlock } from '../model/document-structural-blocks'
import { documentTextFieldParagraphs } from '../model/document-text-fields'

/** Replace flattened result slots in their actual owning arrays. Tables,
 * decorated containers and columns retain their identities and outside content.
 * Extra entries enter the final source container; empty hosts keep an input. */
export function replaceDocumentTocParagraphs(model: DocumentModel, sourceIds: readonly string[], replacement: readonly DocumentBlock[]): void {
  const paragraphs = documentTextFieldParagraphs(model), first = paragraphs.findIndex(paragraph => paragraph.block.id === sourceIds[0])
  if (first < 0 || sourceIds.some((id, offset) => paragraphs[first + offset]?.block.id !== id)) throw new RangeError('目录结果的正文段落顺序已经改变。')
  const slots = paragraphs.slice(first, first + sourceIds.length)
  type Edit = { index: number; blocks: DocumentBlock[] }
  const edits = new Map<DocumentBlock[], Edit[]>(), touched = new Set<DocumentBlock[]>()
  const add = (container: DocumentBlock[], index: number, blocks: DocumentBlock[]) => {
    const pending = edits.get(container) ?? []; pending.push({ index, blocks }); edits.set(container, pending); touched.add(container)
  }
  for (const [index, slot] of slots.entries()) add(slot.container, slot.index,
    index === slots.length - 1 ? replacement.slice(index) : index < replacement.length ? [replacement[index]!] : [])

  // Native result caches omit drawings and decorative atoms. Their placement
  // between known result paragraphs still belongs to the replacement range.
  let position = 0, start = -1, end = -1
  const leaves: Array<{ block: DocumentBlock; container: DocumentBlock[]; index: number; position: number }> = []
  const visit = (blocks: DocumentBlock[]) => {
    for (const [index, block] of blocks.entries()) {
      const current = position++
      if (block.id === sourceIds[0]) start = current
      if (block.id === sourceIds.at(-1)) end = current
      const children = documentBlockChildContainers(block)
      if (!children.length) leaves.push({ block, container: blocks, index, position: current })
      for (const child of children) visit(child)
    }
  }
  visit(model.blocks)
  for (const leaf of leaves) if (leaf.position > start && leaf.position < end && !isDocumentTextBlock(leaf.block)
    && ['image', 'divider'].includes(leaf.block.type)) add(leaf.container, leaf.index, [])
  for (const [container, pending] of edits) for (const edit of pending.sort((a, b) => b.index - a.index)) container.splice(edit.index, 1, ...edit.blocks)
  for (const container of touched) if (!documentTextFieldParagraphs({ blocks: container }).length) container.push(createParagraph())
  if (!documentTextFieldParagraphs(model).length) model.blocks.push(createParagraph())
  const invalidate = (blocks: DocumentBlock[]): boolean => {
    let changed = touched.has(blocks)
    for (const block of blocks) for (const child of documentBlockChildContainers(block)) if (invalidate(child)) { delete block.metadata.html; changed = true }
    return changed
  }
  invalidate(model.blocks)
}
