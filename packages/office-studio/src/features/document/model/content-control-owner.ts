import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from './document-block-host'
import { visitDocumentBlocks } from './document-structural-blocks'

function rangeBlocks(control: DocumentContentControl): Set<string> {
  const ids = new Set([control.blockId, ...(control.blockRange?.blockIds ?? [])])
  if (control.tableRowRange) ids.add(control.tableRowRange.tableId)
  return ids
}

/** Resolve one transaction against stored content. Linked presentations share
 * their source and never contribute an additional physical owner. */
export function documentControlBlockOwners(model: DocumentModel, controls: readonly DocumentContentControl[]) {
  const requested = new Map<DocumentContentControl, Set<string>>()
  const wanted = new Set<string>()
  for (const control of controls) {
    const ids = rangeBlocks(control)
    requested.set(control, ids)
    for (const id of ids) wanted.add(id)
  }
  const locations = new Map<string, DocumentAuxiliaryBlockHost | undefined>()
  const invalid = () => new RangeError('内容控件的块身份缺失、重复或跨越内容区。')
  const collect = (blocks: DocumentModel['blocks'], host?: DocumentAuxiliaryBlockHost) => {
    visitDocumentBlocks(blocks, block => {
      if (!wanted.has(block.id)) return
      if (locations.has(block.id)) throw invalid()
      locations.set(block.id, host)
    })
  }
  collect(model.blocks)
  for (const { blocks, host } of documentStoredBlockHosts(model)) collect(blocks, host)
  if (locations.size !== wanted.size) throw invalid()
  const owners = new Map<DocumentContentControl, DocumentAuxiliaryBlockHost | undefined>()
  for (const [control, ids] of requested) {
    const owner = locations.get(control.blockId)
    for (const id of ids) if (locations.get(id) !== owner) throw invalid()
    owners.set(control, owner)
  }
  return owners
}

export function documentControlBlockOwner(model: DocumentModel, control: DocumentContentControl): DocumentAuxiliaryBlockHost | undefined {
  return documentControlBlockOwners(model, [control]).get(control)
}
