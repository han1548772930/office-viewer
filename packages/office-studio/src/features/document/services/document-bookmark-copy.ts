import type { DocumentBlock } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBookmarkMetadata, documentBookmarkMetadataPatch, documentBookmarkNameKey } from '../model/document-bookmark-anchors'
import { documentId } from '../model/document-model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { remapDocumentBookmarkReferences } from './document-bookmark-references'

const nameClaim = (name: string) => `\u0000office-bookmark-name:${documentBookmarkNameKey(name)}`
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

export function documentBookmarkContentIdentities(metadata?: Record<string, unknown>): string[] {
  return documentBookmarkMetadata(metadata).map(bookmark => bookmark.id)
}
export function reserveDocumentBookmarkContentNames(metadata: Record<string, unknown> | undefined, claimed: Set<string>): void {
  for (const bookmark of documentBookmarkMetadata(metadata)) claimed.add(nameClaim(bookmark.name))
}

/** A repeated public source becomes a new stored host. It gets new bookmark
 * identities, real copied paragraph endpoints and a matching local link map. */
export function copyDocumentBookmarkContent(metadata: Record<string, unknown> | undefined, blocks: DocumentBlock[], blockIds: ReadonlyMap<string, string>,
  claimed: Set<string>, identityMap?: Map<string, string>): Record<string, unknown> | undefined {
  const bookmarks = documentBookmarkMetadata(metadata)
  if (!bookmarks.length) return metadata ? cloneModel(metadata) : undefined
  const names = new Map<string, string>(), copiedNames = new Map<string, string>(), ids = new Map<string, string>()
  for (const bookmark of bookmarks) {
    let id = identityMap?.get(bookmark.id)
    if (id === undefined) {
      let attempts = 0
      do { if (++attempts > 100_000) throw new RangeError('复制书签身份超过分配预算。'); id = documentId('bookmark') } while (claimed.has(id))
    }
    claimed.add(id)
    ids.set(bookmark.id, id); identityMap?.set(bookmark.id, id)
    const publicAlias = bookmark.metadata?.nameContract === 'univer', limit = publicAlias ? 256 : 40
    const normalized = publicAlias ? bookmark.name : bookmark.name.normalize('NFC').replace(/[^\p{L}\p{N}_]/gu, '_')
    const base = !publicAlias && !/^[\p{L}_]/u.test(normalized) ? `Bookmark_${normalized}` : normalized
    let name = '', index = 1
    do {
      if (index > 100_000) throw new RangeError('复制书签名称超过身份分配预算。')
      const suffix = `_Copy${index++}`, maximum = limit - suffix.length
      let prefix = base.slice(0, maximum)
      if (prefix.length && /[\uD800-\uDBFF]/.test(prefix.at(-1)!)) prefix = prefix.slice(0, -1)
      name = prefix + suffix
    } while (claimed.has(nameClaim(name)))
    claimed.add(nameClaim(name)); copiedNames.set(bookmark.id, name)
    if (!names.has(bookmark.name)) names.set(bookmark.name, name)
  }
  const map = (value: string) => ids.get(value) ?? names.get(value)
  const copied = bookmarks.map(bookmark => {
    const startId = blockIds.get(bookmark.start.blockId), endId = blockIds.get(bookmark.end.blockId)
    if (!startId || !endId) throw new RangeError('复制书签的端点未指向同一来源内容区。')
    const id = ids.get(bookmark.id)!, name = copiedNames.get(bookmark.id)!, source = bookmark.metadata?.univerBodyBookmarkSource
    return { ...cloneModel(bookmark), id, name, host: undefined, hidden: name.startsWith('_'),
      start: { ...bookmark.start, blockId: startId }, end: { ...bookmark.end, blockId: endId },
      ...(record(source) ? { metadata: { ...cloneModel(bookmark.metadata), univerBodyBookmarkSource: { ...cloneModel(source), rangeId: id,
        properties: { ...(record(source.properties) ? cloneModel(source.properties) : {}), bookmarkId: name } } } } : {}) }
  })
  remapDocumentBookmarkReferences(blocks, map)
  const result = cloneModel(metadata ?? {}), source = result.univerBodySource
  if (record(source)) {
    if (Array.isArray(source.modeledRangeIds)) source.modeledRangeIds = source.modeledRangeIds.map(value => typeof value === 'string' ? ids.get(value) ?? value : value)
    if (record(source.body) && Array.isArray(source.body.customRanges)) for (const range of source.body.customRanges) {
      if (!record(range)) continue
      if (range.rangeType === 3 && typeof range.rangeId === 'string' && ids.has(range.rangeId)) {
        const originalId = range.rangeId
        range.rangeId = ids.get(originalId)
        if (record(range.properties) && typeof range.properties.bookmarkId === 'string') range.properties.bookmarkId = copiedNames.get(originalId) ?? range.properties.bookmarkId
      } else if (range.rangeType === 0 && record(range.properties) && typeof range.properties.bookmarkId === 'string') range.properties.bookmarkId = map(range.properties.bookmarkId) ?? range.properties.bookmarkId
    }
  }
  visitDocumentBlocks(blocks, block => {
    const source = block.metadata.univerBodyParagraphSource
    if (record(source) && Array.isArray(source.boundaryTokens)) for (const token of source.boundaryTokens) if (record(token)
      && typeof token.sourceRangeId === 'string' && ids.has(token.sourceRangeId)) token.sourceRangeId = ids.get(token.sourceRangeId)
  })
  result.officeBookmarks = documentBookmarkMetadataPatch(copied)
  return result
}
