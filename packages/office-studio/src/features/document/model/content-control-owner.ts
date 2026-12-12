import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from './document-block-host'
import { visitDocumentBlocks } from './document-structural-blocks'

/** A control id is not enough to resolve imported blocks with colliding identities.
 * Only examine stored stories. A linked header does not create another owner. */
export function documentControlBlockOwner(model: DocumentModel, control: DocumentContentControl): DocumentAuxiliaryBlockHost | undefined {
  const ids = new Set([control.blockId, ...(control.blockRange?.blockIds ?? [])])
  if (control.tableRowRange) ids.add(control.tableRowRange.tableId)
  const found = new Set<string>()
  let owner: DocumentAuxiliaryBlockHost | undefined
  const invalid = () => new RangeError('内容控件的块身份缺失、重复或跨越内容区。')
  const collect = (blocks: DocumentModel['blocks'], host?: DocumentAuxiliaryBlockHost) => {
    visitDocumentBlocks(blocks, block => {
      if (!ids.has(block.id)) return
      if (found.has(block.id) || found.size && owner !== host) throw invalid()
      found.add(block.id)
      owner = host
    })
  }
  collect(model.blocks)
  for (const { blocks, host } of documentStoredBlockHosts(model)) collect(blocks, host)
  if (found.size !== ids.size) throw invalid()
  return owner
}
