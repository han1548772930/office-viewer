import { DocBlockType, DocHostKind, documentNotesByKind } from '../domain/document-kinds'
import type { DocumentModel } from '../domain/model'
import { getDocumentEntityPermissionObjectId, getDocumentParagraphPermissionObjectId, getDocumentSectionPermissionObjectId,
  parseDocumentPermissionObjectId, type DocumentPermissionObjectAddress } from '../features/document/permissions/document-permission-object-id'
import { permissionTargetsForBlock, permissionTargetsForImage, type DocumentPermissionTarget } from '../features/document/permissions/document-permissions'
import { findDocumentBlock } from '../features/document/model/document-model'
import { documentBlockHostId, sameDocumentBlockHost } from '../features/document/model/document-block-host'
import { documentModelForBlockHost, resolveDocumentBlockHost } from '../features/document/services/document-block-host'
import { documentSectionIds } from '../features/document/services/section-header-footer'
import { documentShapePlaceholderIndex } from '../features/document/shapes/document-shape-anchors'
import { documentChartPlaceholderIndex } from '../features/document/charts/document-chart-model'
import { documentBookmarkMetadata } from '../features/document/model/document-bookmark-anchors'
import { documentLocalSectionId, documentPublicSectionId } from '../features/document/model/document-public-section-id'
import { resolveDocumentSegmentHost } from './document-segments'

export { getDocumentEntityPermissionObjectId, getDocumentParagraphPermissionObjectId, getDocumentSectionPermissionObjectId }

export interface DocumentPermissionObjectResolution {
  address?: DocumentPermissionObjectAddress
  target?: DocumentPermissionTarget
  targets: DocumentPermissionTarget[]
  parentObjectIds: string[]
  canonicalObjectId: string
}

/** Resolve live parents before every permission query/write. Stable global IDs
 * keep the existing authority; segment IDs additionally validate actual owners. */
export function resolveDocumentPermissionObject(model: DocumentModel, objectId: string): DocumentPermissionObjectResolution {
  if (objectId === model.id) return { targets: [], parentObjectIds: [], canonicalObjectId: objectId }
  const address = parseDocumentPermissionObjectId(objectId)
  if (!address) throw new RangeError('文档权限对象路径无效。')
  const host = resolveDocumentSegmentHost(model, address.segmentId), scoped = host ? documentModelForBlockHost(model, host) : model
  const segmentId = host ? documentBlockHostId(resolveDocumentBlockHost(model, host).sourceHost) : ''
  const parents: DocumentPermissionTarget[] = [], parentObjectIds: string[] = []
  const addParents = (targets: readonly DocumentPermissionTarget[]) => {
    for (const target of targets) if (!parents.some(current => current.scope === target.scope && current.id === target.id)) parents.push(target)
  }
  let canonicalObjectId: string
  if (address.kind === 'section') {
    const localId = documentLocalSectionId(model, address.id)
    if (address.segmentId || !localId) throw new RangeError('文档权限节不存在。')
    canonicalObjectId = getDocumentSectionPermissionObjectId('', address.id)
    return { address, target: { scope: 'section', id: canonicalObjectId }, targets: [{ scope: 'section', id: localId }, { scope: 'section', id: canonicalObjectId }], parentObjectIds, canonicalObjectId }
  }
  if (address.kind === 'paragraph') {
    const block = findDocumentBlock(scoped, address.id)
    if (!block) throw new RangeError('文档权限段落不存在。')
    addParents(permissionTargetsForBlock(scoped, address.id))
    canonicalObjectId = getDocumentParagraphPermissionObjectId(segmentId, address.id)
  } else {
    canonicalObjectId = getDocumentEntityPermissionObjectId(segmentId, address.entityType, address.id)
    let found = false
    const block = findDocumentBlock(scoped, address.id)
    if (block && (address.entityType === block.type || address.entityType === 'block' || address.entityType === 'drawing' && block.type === DocBlockType.Image)) {
      found = true; addParents(permissionTargetsForBlock(scoped, address.id))
    }
    if (address.entityType === 'drawing' || address.entityType === 'image') {
      const entries = permissionTargetsForImage(scoped, address.id)
      if (entries.length) { found = true; addParents(entries) }
    }
    if (['drawing', 'shape', 'chart'].includes(address.entityType)) {
      const shape = documentShapePlaceholderIndex(model).get(address.id), chart = documentChartPlaceholderIndex(model).get(address.id)
      const owner = shape ?? chart
      if (owner && sameDocumentBlockHost(owner.host, host)) { found = true; addParents(permissionTargetsForBlock(scoped, owner.paragraph.id)) }
    }
    if (['content-control', 'contentControl', 'sdt'].includes(address.entityType)) {
      const control = scoped.contentControls?.find(control => control.id === address.id)
      if (control) { found = true; addParents(permissionTargetsForBlock(scoped, control.blockId)) }
    }
    if (address.entityType === 'bookmark') {
      const bookmark = documentBookmarkMetadata(model.metadata).find(bookmark => bookmark.id === address.id && sameDocumentBlockHost(bookmark.host, host))
      if (bookmark) { found = true; addParents(permissionTargetsForBlock(scoped, bookmark.start.blockId)); addParents(permissionTargetsForBlock(scoped, bookmark.end.blockId)) }
    }
    if (!found) throw new RangeError('文档权限实体不存在或不属于指定内容区。')
  }
  if (host?.kind === DocHostKind.Note) {
    const note = documentNotesByKind(model, host.noteKind)?.[host.noteId]
    if (note?.referenceBlockId) addParents(permissionTargetsForBlock(model, note.referenceBlockId))
  }
  if (host?.kind === DocHostKind.Story) {
    // Linked owners can be used by several sections. Each section is a ceiling.
    for (const sectionId of documentSectionIds(model)) {
      const owner = resolveDocumentBlockHost(model, { ...host, sectionId }).sourceHost
      if (sameDocumentBlockHost(owner, host)) addParents([{ scope: 'section', id: sectionId }])
    }
  }
  // IDs are unique across the document's owned trees. Segment validation stays
  // in this adapter; the rule addresses the same stable target as UI commands.
  const target: DocumentPermissionTarget = { scope: address.kind, id: address.id }
  for (const parent of parents) {
    if (parent.scope === 'section') parentObjectIds.push(parseDocumentPermissionObjectId(parent.id) ? parent.id : getDocumentSectionPermissionObjectId('', documentPublicSectionId(model, parent.id)))
    else if (parent.scope === 'paragraph' && parent.id !== address.id && !parseDocumentPermissionObjectId(parent.id)) {
      parentObjectIds.push(getDocumentParagraphPermissionObjectId(segmentId, parent.id))
    }
  }
  return { address, target, targets: [...parents, target], parentObjectIds: [...new Set(parentObjectIds)], canonicalObjectId }
}

export function getDocumentParagraphParentPermissionObjectIds(model: DocumentModel, segmentId: string, paragraphId: string): string[] {
  return resolveDocumentPermissionObject(model, getDocumentParagraphPermissionObjectId(segmentId, paragraphId)).parentObjectIds
}
export function getDocumentEntityParentPermissionObjectIds(model: DocumentModel, segmentId: string, entityType: string, entityId: string): string[] {
  return resolveDocumentPermissionObject(model, getDocumentEntityPermissionObjectId(segmentId, entityType, entityId)).parentObjectIds
}
