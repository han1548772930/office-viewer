import type { DocumentBlock, DocumentModel, InlineRun } from '../../../domain/model'
import { OFFICE_EMBEDDED_DOC_BLOCK, OFFICE_EMBEDDED_DOC_INLINE, readOfficeEmbeddedDocBlock,
  readOfficeEmbeddedDocInline, type OfficeEmbeddedAnchor } from '../../../domain/office-embedded-anchor'
import { documentEditingBlockHost, documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { visitDocumentBlocks } from '../model/document-structural-blocks'

export interface DocumentEmbeddedCarrier {
  block: DocumentBlock
  run?: InlineRun
  host?: DocumentAuxiliaryBlockHost
  hostAnchorId: string
  startOffset: number
  metadata: Record<string, unknown>
  key: typeof OFFICE_EMBEDDED_DOC_BLOCK | typeof OFFICE_EMBEDDED_DOC_INLINE
  anchor: OfficeEmbeddedAnchor
}

/** Inline Office objects own one existing image atom, preserving surrounding
 * paragraph text. All stored stories share the same carrier protocol. */
export function documentEmbeddedCarriersInBlocks(blocks: DocumentBlock[], host?: DocumentAuxiliaryBlockHost): DocumentEmbeddedCarrier[] {
  const result: DocumentEmbeddedCarrier[] = []
  visitDocumentBlocks(blocks, block => {
    const anchor = readOfficeEmbeddedDocBlock(block.metadata)
    if (anchor) result.push({ block, hostAnchorId: block.id, startOffset: 0, metadata: block.metadata,
      key: OFFICE_EMBEDDED_DOC_BLOCK, anchor, ...(host ? { host } : {}) })
    let offset = 0
    for (const run of block.runs) {
      const inline = run.text === '\uFFFC' && readOfficeEmbeddedDocInline(run.metadata)
      if (inline && run.metadata) result.push({ block, run, hostAnchorId: run.id, startOffset: offset,
        metadata: run.metadata, key: OFFICE_EMBEDDED_DOC_INLINE, anchor: inline, ...(host ? { host } : {}) })
      offset += run.text.length
    }
  })
  return result
}

export function documentEmbeddedCarriers(model: DocumentModel): DocumentEmbeddedCarrier[] {
  const result = documentEmbeddedCarriersInBlocks(model.blocks, documentEditingBlockHost(model))
  if (!documentEditingBlockHost(model)) for (const entry of documentStoredBlockHosts(model)) {
    result.push(...documentEmbeddedCarriersInBlocks(entry.blocks, entry.host))
  }
  return result
}

export function documentEmbeddedCarrier(model: DocumentModel, hostAnchorId: string): DocumentEmbeddedCarrier | undefined {
  return documentEmbeddedCarriers(model).find(carrier => carrier.hostAnchorId === hostAnchorId)
}
