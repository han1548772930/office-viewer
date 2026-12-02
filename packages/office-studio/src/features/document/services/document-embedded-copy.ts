import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { FEmbedHostSurface, type OfficeEmbedDescriptor } from '../../../domain/office-embed'
import { cloneModel } from '../../../domain/serialization'
import { copyOfficeEmbedCarrier } from '../../embedding/office-embed-copy'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../../embedding/office-embed-model'
import { documentEmbeddedCarriersInBlocks } from './document-embedded-carriers'
import { assertDocumentPermission, permissionTargetsForBlock, type DocumentPermissionContext } from '../permissions/document-permissions'
import { OFFICE_OLE_CLIPBOARD_FILES, assertOfficeOleCopyFiles, captureOfficeOleCopyFiles, officeOleCopyFileIds } from '../../attachments/office-ole-copy'
import { mergeOfficeOleFiles, readOfficeOleResource } from '../../attachments/office-ole-resource'
import { readOfficeOleOccurrence, type OfficeOleFile } from '../../../domain/office-ole-attachment'
import { visitDocumentBlocks } from '../model/document-structural-blocks'

const CLIPBOARD_EMBED = 'documentClipboardEmbed'

/** Only the selected real carriers receive their matching relationship author. */
export function projectDocumentClipboardEmbeds(model: DocumentModel, blocks: DocumentBlock[]): void {
  const resource = readOfficeEmbedResource(model)
  for (const carrier of documentEmbeddedCarriersInBlocks(blocks)) {
    delete carrier.metadata[CLIPBOARD_EMBED]
    const descriptor = resource.embeds[carrier.anchor.embeddingId]
    if (descriptor && descriptor.hostAnchorId === carrier.hostAnchorId && descriptor.lifecycle !== 'soft-deleted') {
      carrier.metadata[CLIPBOARD_EMBED] = cloneModel(descriptor)
    }
  }
  const files: Record<string, OfficeOleFile> = Object.create(null)
  visitDocumentBlocks(blocks, block => {
    delete block.metadata[OFFICE_OLE_CLIPBOARD_FILES]
    for (const run of block.runs) if (run.metadata && readOfficeOleOccurrence(run.metadata)) Object.assign(files, captureOfficeOleCopyFiles(model, run.metadata))
  })
  if (Object.keys(files).length && blocks[0]) blocks[0].metadata[OFFICE_OLE_CLIPBOARD_FILES] = { version: 1, files }
}

/** Runs on a detached candidate alongside normal paragraph ID rebinding. */
export function copyDocumentEmbeddedBlocks(copies: DocumentBlock[], blockIds: ReadonlyMap<string, string>,
  source: DocumentModel, destination: DocumentModel, permission?: DocumentPermissionContext,
  runIds: ReadonlyMap<string, string> = new Map()): void {
  const sourceResource = readOfficeEmbedResource(source), resource = readOfficeEmbedResource(destination)
  const previousIds = new Map([...blockIds].map(([before, after]) => [after, before]))
  const previousRuns = new Map([...runIds].map(([before, after]) => [after, before]))
  let changed = false
  const copiedFiles = { ...readOfficeOleResource(source).files }
  visitDocumentBlocks(copies, block => {
    const projected = block.metadata[OFFICE_OLE_CLIPBOARD_FILES]
    if (projected !== undefined) {
      if (!projected || typeof projected !== 'object' || Array.isArray(projected) || Reflect.get(projected, 'version') !== 1)
        throw new TypeError('文档附件剪贴板的文件目录无效。')
      const files = Reflect.get(projected, 'files')
      Object.assign(copiedFiles, assertOfficeOleCopyFiles({}, files))
      delete block.metadata[OFFICE_OLE_CLIPBOARD_FILES]
    }
  })
  visitDocumentBlocks(copies, block => {
    for (const run of block.runs) if (run.metadata && readOfficeOleOccurrence(run.metadata)) {
      if (permission) {
        const sourceId = previousIds.get(block.id)
        if (!sourceId) throw new TypeError('复制附件缺少真实来源块映射。')
        const targets = permissionTargetsForBlock(source, sourceId)
        assertDocumentPermission(source.permissionRules ?? [], permission, 'view', targets)
        assertDocumentPermission(source.permissionRules ?? [], permission, 'copy', targets)
      }
      const required = Object.fromEntries([...officeOleCopyFileIds(run.metadata)].map(id => [id, copiedFiles[id]]))
      mergeOfficeOleFiles(destination, assertOfficeOleCopyFiles(run.metadata, required))
    }
  })
  for (const carrier of documentEmbeddedCarriersInBlocks(copies)) {
    const { anchor, block } = carrier
    const raw = carrier.metadata[CLIPBOARD_EMBED]
    const descriptor = (raw ?? sourceResource.embeds[anchor.embeddingId]) as OfficeEmbedDescriptor | undefined
    const previousAnchorId = carrier.run ? previousRuns.get(carrier.run.id) : previousIds.get(block.id)
    if (descriptor && (descriptor.embedId !== anchor.embeddingId || descriptor.hostAnchorId !== previousAnchorId
      || descriptor.entry !== FEmbedHostSurface.DocBlock || descriptor.lifecycle === 'soft-deleted')) throw new TypeError('复制嵌入关系与实际文档块不匹配。')
    if (permission) {
      const sourceId = previousIds.get(block.id)
      if (!sourceId) throw new RangeError('复制嵌入对象缺少真实的来源块映射。')
      const targets = permissionTargetsForBlock(source, sourceId)
      assertDocumentPermission(source.permissionRules ?? [], permission, 'view', targets)
      assertDocumentPermission(source.permissionRules ?? [], permission, 'copy', targets)
    }
    const copied = copyOfficeEmbedCarrier(anchor, { hostUnitId: destination.id!, hostType: 1,
      hostAnchorId: carrier.hostAnchorId, entry: FEmbedHostSurface.DocBlock, descriptor })
    carrier.metadata[carrier.key] = copied.anchor
    delete carrier.metadata[CLIPBOARD_EMBED]
    delete block.metadata.officeEmbedSplit
    if (copied.descriptor) {
      if (resource.embeds[copied.descriptor.embedId]) throw new TypeError('复制嵌入标识与目标文档冲突。')
      resource.embeds[copied.descriptor.embedId] = copied.descriptor
      changed = true
    }
  }
  if (changed) writeOfficeEmbedResource(destination, resource)
}

/** A scoped story carries document resources, but only its real carriers may publish new relationships. */
export function mergeDocumentEmbeddedHostCopies(model: DocumentModel, scoped: DocumentModel): void {
  const resource = readOfficeEmbedResource(model), local = readOfficeEmbedResource(scoped)
  let changed = false
  for (const carrier of documentEmbeddedCarriersInBlocks(scoped.blocks)) {
    const descriptor = local.embeds[carrier.anchor.embeddingId]
    if (!descriptor || descriptor.hostAnchorId !== carrier.hostAnchorId || descriptor.lifecycle === 'soft-deleted') continue
    const existing = resource.embeds[descriptor.embedId]
    if (existing) {
      if (existing.hostAnchorId !== carrier.hostAnchorId) throw new TypeError('嵌入关系不能被多个内容区共享。')
      continue
    }
    resource.embeds[descriptor.embedId] = cloneModel(descriptor)
    changed = true
  }
  if (changed) writeOfficeEmbedResource(model, resource)
  const files = readOfficeOleResource(scoped).files
  visitDocumentBlocks(scoped.blocks, block => {
    for (const run of block.runs) if (run.metadata && readOfficeOleOccurrence(run.metadata)) {
      const required = Object.fromEntries([...officeOleCopyFileIds(run.metadata)].map(id => [id, files[id]]))
      mergeOfficeOleFiles(model, assertOfficeOleCopyFiles(run.metadata, required))
    }
  })
}
