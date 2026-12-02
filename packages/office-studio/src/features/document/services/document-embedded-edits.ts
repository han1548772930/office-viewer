import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { OFFICE_EMBEDDED_DOC_BLOCK, readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import { FEmbedHostSurface } from '../../../domain/office-embed'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../../embedding/office-embed-model'
import { documentEditingBlockHost, documentStoredBlockHosts } from '../model/document-block-host'
import { blockAtPoint, clampPoint, createParagraph, findDocumentBlockContainer, orderedSelection, runText, sameTarget, selectionCollapsed,
  textTargets, type DocumentPoint, type DocumentSelection } from '../model/document-model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { documentEmbeddedCarriers } from './document-embedded-carriers'

function embeddedBlocks(model: DocumentModel): Map<string, DocumentBlock> {
  const blocks = new Map<string, DocumentBlock>()
  const add = (block: DocumentBlock) => { if (readOfficeEmbeddedDocBlock(block.metadata)) blocks.set(block.id, block) }
  visitDocumentBlocks(model.blocks, add)
  if (!documentEditingBlockHost(model)) for (const entry of documentStoredBlockHosts(model)) visitDocumentBlocks(entry.blocks, add)
  return blocks
}

export function hasDocumentEmbeddedBlocks(model: DocumentModel): boolean {
  return documentEmbeddedCarriers(model).length > 0
}

export function clearDocumentEmbeddedCarrier(block: DocumentBlock): void {
  delete block.metadata[OFFICE_EMBEDDED_DOC_BLOCK]
  delete block.metadata.officeEmbeddedDocLayout
  delete block.metadata.univerBodyCustomBlock
  delete block.metadata.officeEmbedSplit
}

/** Call after editability checks, on the same detached content candidate. */
export function documentEmbeddedTextInsertionPoint(model: DocumentModel, requested: DocumentPoint): DocumentPoint {
  const point = clampPoint(model, requested), block = blockAtPoint(model, point)
  if (!block || !readOfficeEmbeddedDocBlock(block.metadata)) return point
  const container = findDocumentBlockContainer(model, block.id)
  if (!container) throw new RangeError('嵌入对象的插入位置已不存在。')
  const paragraph = createParagraph()
  paragraph.style = { ...block.style }
  container.splice(container.indexOf(block) + (point.offset > 0 ? 1 : 0), 0, paragraph)
  return point.row === undefined ? { blockId: paragraph.id, offset: 0, pageAffinity: point.pageAffinity }
    : { ...point, cellBlockId: paragraph.id, offset: 0 }
}

/** The displayed caption is one embedded object, including older multicharacter captions. */
export function documentEmbeddedTextSelection(model: DocumentModel, selection: DocumentSelection): DocumentSelection {
  if (selection.tableSelection || selectionCollapsed(selection)) return selection
  const ordered = orderedSelection(model, selection)
  let start = ordered.start, end = ordered.end
  const targets = textTargets(model), first = blockAtPoint(model, start), last = blockAtPoint(model, end)
  if (first && readOfficeEmbeddedDocBlock(first.metadata)) {
    if (start.offset < runText(first.runs).length) start = { ...start, offset: 0 }
    else if (!sameTarget(start, end)) {
      const next = targets[targets.findIndex(target => sameTarget(target, start)) + 1]
      if (next) start = { ...next, offset: 0 }
    }
  }
  if (last && readOfficeEmbeddedDocBlock(last.metadata)) {
    if (end.offset > 0) end = { ...end, offset: runText(last.runs).length }
    else if (!sameTarget(start, end)) {
      const previous = targets[targets.findIndex(target => sameTarget(target, end)) - 1]
      const block = previous && blockAtPoint(model, previous)
      if (previous && block) end = { ...previous, offset: runText(block.runs).length }
    }
  }
  return { ...selection, anchor: start, focus: end }
}

/** Host history owns the descriptor transition. The child source stays independently owned. */
export function reconcileDocumentEmbeddedEdits(before: DocumentModel, after: DocumentModel): void {
  const previous = embeddedBlocks(before), current = embeddedBlocks(after)
  for (const [id, block] of current) {
    const source = previous.get(id)
    if (!source || runText(source.runs) === runText(block.runs)) continue
    const oldAnchor = readOfficeEmbeddedDocBlock(source.metadata), nextAnchor = readOfficeEmbeddedDocBlock(block.metadata)
    if (oldAnchor?.embeddingId !== nextAnchor?.embeddingId) continue
    clearDocumentEmbeddedCarrier(block)
    current.delete(id)
  }
  const previousCarriers = new Map(documentEmbeddedCarriers(before).map(carrier => [carrier.hostAnchorId, carrier]))
  const currentCarriers = new Map(documentEmbeddedCarriers(after).map(carrier => [carrier.hostAnchorId, carrier]))
  const resource = readOfficeEmbedResource(after)
  let changed = false
  for (const descriptor of Object.values(resource.embeds)) {
    if (descriptor.entry !== FEmbedHostSurface.DocBlock || descriptor.lifecycle === 'soft-deleted') continue
    const source = previousCarriers.get(descriptor.hostAnchorId)
    if (!source || source.anchor.embeddingId !== descriptor.embedId) continue
    if (currentCarriers.get(descriptor.hostAnchorId)?.anchor.embeddingId === descriptor.embedId) continue
    descriptor.lifecycle = 'soft-deleted'
    descriptor.updatedAt = Date.now()
    changed = true
  }
  if (changed) writeOfficeEmbedResource(after, resource)
}
