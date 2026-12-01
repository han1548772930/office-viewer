import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { OFFICE_EMBEDDED_DOC_BLOCK, readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import { FEmbedHostSurface, type OfficeEmbedDescriptor } from '../../../domain/office-embed'
import { cloneModel } from '../../../domain/serialization'
import { copyOfficeEmbedCarrier } from '../../embedding/office-embed-copy'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../../embedding/office-embed-model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { assertDocumentPermission, permissionTargetsForBlock, type DocumentPermissionContext } from '../permissions/document-permissions'

const CLIPBOARD_EMBED = 'documentClipboardEmbed'

/** Only the selected real carriers receive their matching relationship author. */
export function projectDocumentClipboardEmbeds(model: DocumentModel, blocks: DocumentBlock[]): void {
  const resource = readOfficeEmbedResource(model)
  visitDocumentBlocks(blocks, block => {
    delete block.metadata[CLIPBOARD_EMBED]
    const anchor = readOfficeEmbeddedDocBlock(block.metadata), descriptor = anchor && resource.embeds[anchor.embeddingId]
    if (descriptor && descriptor.hostAnchorId === block.id && descriptor.lifecycle !== 'soft-deleted') {
      block.metadata[CLIPBOARD_EMBED] = cloneModel(descriptor)
    }
  })
}

/** Runs on a detached candidate alongside normal paragraph ID rebinding. */
export function copyDocumentEmbeddedBlocks(copies: DocumentBlock[], blockIds: ReadonlyMap<string, string>,
  source: DocumentModel, destination: DocumentModel, permission?: DocumentPermissionContext): void {
  const sourceResource = readOfficeEmbedResource(source), resource = readOfficeEmbedResource(destination)
  const previousIds = new Map([...blockIds].map(([before, after]) => [after, before]))
  let changed = false
  visitDocumentBlocks(copies, block => {
    const anchor = readOfficeEmbeddedDocBlock(block.metadata)
    if (!anchor) return
    const raw = block.metadata[CLIPBOARD_EMBED]
    const descriptor = (raw ?? sourceResource.embeds[anchor.embeddingId]) as OfficeEmbedDescriptor | undefined
    if (descriptor && (descriptor.embedId !== anchor.embeddingId || descriptor.hostAnchorId !== previousIds.get(block.id)
      || descriptor.entry !== FEmbedHostSurface.DocBlock || descriptor.lifecycle === 'soft-deleted')) throw new TypeError('复制嵌入关系与实际文档块不匹配。')
    if (permission) {
      const sourceId = previousIds.get(block.id)
      if (!sourceId) throw new RangeError('复制嵌入对象缺少真实的来源块映射。')
      const targets = permissionTargetsForBlock(source, sourceId)
      assertDocumentPermission(source.permissionRules ?? [], permission, 'view', targets)
      assertDocumentPermission(source.permissionRules ?? [], permission, 'copy', targets)
    }
    const copied = copyOfficeEmbedCarrier(anchor, { hostUnitId: destination.id!, hostType: 1,
      hostAnchorId: block.id, entry: FEmbedHostSurface.DocBlock, descriptor })
    block.metadata[OFFICE_EMBEDDED_DOC_BLOCK] = copied.anchor
    delete block.metadata[CLIPBOARD_EMBED]
    delete block.metadata.officeEmbedSplit
    if (copied.descriptor) {
      if (resource.embeds[copied.descriptor.embedId]) throw new TypeError('复制嵌入标识与目标文档冲突。')
      resource.embeds[copied.descriptor.embedId] = copied.descriptor
      changed = true
    }
  })
  if (changed) writeOfficeEmbedResource(destination, resource)
}

/** A scoped story carries document resources, but only its real carriers may publish new relationships. */
export function mergeDocumentEmbeddedHostCopies(model: DocumentModel, scoped: DocumentModel): void {
  const resource = readOfficeEmbedResource(model), local = readOfficeEmbedResource(scoped)
  let changed = false
  visitDocumentBlocks(scoped.blocks, block => {
    const anchor = readOfficeEmbeddedDocBlock(block.metadata), descriptor = anchor && local.embeds[anchor.embeddingId]
    if (!descriptor || descriptor.hostAnchorId !== block.id || descriptor.lifecycle === 'soft-deleted') return
    const existing = resource.embeds[descriptor.embedId]
    if (existing) {
      if (existing.hostAnchorId !== block.id) throw new TypeError('嵌入关系不能被多个内容区共享。')
      return
    }
    resource.embeds[descriptor.embedId] = cloneModel(descriptor)
    changed = true
  })
  if (changed) writeOfficeEmbedResource(model, resource)
}
