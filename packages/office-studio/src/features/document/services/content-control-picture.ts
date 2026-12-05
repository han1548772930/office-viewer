import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import { documentBlockHostForId, documentStoredBlockHosts, sameDocumentBlockHost } from '../model/document-block-host'
import { documentContentControlOwnedBlockIds, resolveDocumentContentControlBlocks } from '../model/content-control-block-range'
import { documentImageEntries, type DocumentImageEntry } from '../images/document-image-model'

/** Resolve a picture through its physical control range, including stored
 * stories. A stale pointer or an unrelated picture does not fill a form. */
export function documentContentControlPicture(model: DocumentModel, control: DocumentContentControl): DocumentImageEntry | undefined {
  const pointer = control.metadata?.pictureBlockId
  if (pointer === undefined) return
  const invalid = () => new RangeError('图片内容控件的对象不属于其实际内容范围：' + control.id)
  if (typeof pointer !== 'string' || !pointer) throw invalid()
  const host = documentBlockHostForId(model, control.blockRange?.blockIds[0] ?? control.blockId)
  const stored = host && documentStoredBlockHosts(model).find(entry => sameDocumentBlockHost(entry.host, host))
  const scoped = stored ? { ...model, blocks: stored.blocks } : model
  const entries = documentImageEntries(scoped).filter(entry => entry.imageId === pointer), entry = entries[0]
  if (!entry || entries.length !== 1) throw invalid()
  if (control.blockRange && documentContentControlOwnedBlockIds(resolveDocumentContentControlBlocks(scoped, control.blockRange)).has(entry.block.id)) return entry
  if (entry.inline && entry.block.id === control.blockId && entry.inline.startOffset >= control.startOffset && entry.inline.endOffset <= control.endOffset) return entry
  const index = entry.container.indexOf(entry.block), anchor = entry.container[index - 1], tail = entry.container[index + 1], meta = entry.block.metadata
  if (!entry.inline && anchor && tail && anchor.id === control.blockId && meta.pictureInputAnchor === true
    && meta.contentControlId === control.id && meta.anchorBlockId === anchor.id && meta.tailBlockId === tail.id
    && control.metadata?.pictureAnchorBlockId === anchor.id && control.metadata?.pictureTailBlockId === tail.id) return entry
  throw invalid()
}
