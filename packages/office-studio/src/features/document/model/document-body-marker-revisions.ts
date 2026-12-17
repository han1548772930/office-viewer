import { DocHostKind, DocRevisionKind, isDocumentNoteKind, isDocumentRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentId, runText } from './document-model'
import { isDocumentTextBoundary } from './document-story'
import { documentStoredBlockHosts } from './document-block-host'
import { documentBlockChildContainers } from './document-structural-blocks'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection, validateDocumentNoteBodyMarkerSource,
  type DocumentNoteBodyMarker } from './document-note-body-marker'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets } from './document-note-boundary'
import { compareDocumentNoteBoundaries } from './document-note-boundary-edit'

export interface DocumentBodyMarkerAnchor {
  blockId: string
  offset: number
  noteReferenceCount: number
  bodyMarkerCount: number
}
interface MarkerRevisionBase {
  id: string
  noteKind: 'footnote' | 'endnote'
  noteId: string
  markerId: string
  author: string
  authorId?: string
  date?: string
}
/** A removed marker retains its own format/source, independently of plain text. */
export type DocumentBodyMarkerRevision = MarkerRevisionBase & (
  | { kind: 'insertion'; blockId: string }
  | { kind: 'deletion'; anchor: DocumentBodyMarkerAnchor; source: DocumentNoteBodyMarker['source'] }
)
interface MarkerRecord extends DocumentBodyMarkerAnchor {
  noteKind: 'footnote' | 'endnote'
  noteId: string
  block: DocumentBlock
  marker: DocumentNoteBodyMarker
}

export function documentBodyMarkerRecords(model: DocumentModel): Map<string, MarkerRecord> {
  const records = new Map<string, MarkerRecord>()
  for (const { host, blocks } of documentStoredBlockHosts(model)) {
    if (host.kind !== DocHostKind.Note) continue
    const visit = (items: DocumentBlock[]) => { for (const block of items) {
      const collection = documentNoteBodyMarkerCollection(block)
      if (collection && collection.kind !== host.noteKind) throw new RangeError('正文标记与注释宿主类型不同。')
      for (const [bodyMarkerCount, marker] of (collection?.markers ?? []).entries()) {
        if (records.has(marker.id)) throw new RangeError('正文标记身份被多个注释段落共用。')
        records.set(marker.id, { blockId: block.id, offset: marker.offset, noteReferenceCount: marker.noteReferenceCount,
          bodyMarkerCount, noteKind: host.noteKind, noteId: host.noteId, block, marker })
      }
      for (const children of documentBlockChildContainers(block)) visit(children)
    } }
    visit(blocks)
  }
  return records
}

export function documentBodyMarkerRevisionAnchor(model: DocumentModel, change: DocumentBodyMarkerRevision,
  records = documentBodyMarkerRecords(model)): DocumentBodyMarkerAnchor {
  if (!change || !isDocumentRevisionKind(change.kind) || !isDocumentNoteKind(change.noteKind)
    || [change.id, change.noteId, change.markerId].some(id => typeof id !== 'string' || !id.trim() || id.length > 4096)
    || typeof change.author !== 'string' || change.author.length > 1024 || /[\u0000-\u001f\u007f]/u.test(change.author)
    || change.date !== undefined && (typeof change.date !== 'string' || change.date.length > 64 || /[\u0000-\u001f\u007f]/u.test(change.date))) {
    throw new TypeError('正文标记修订的身份或类型无效。')
  }
  if (change.kind === DocRevisionKind.Insertion) {
    const marker = records.get(change.markerId)
    if (!marker || marker.blockId !== change.blockId || marker.noteId !== change.noteId || marker.noteKind !== change.noteKind) {
      throw new RangeError('正文标记插入修订已失去实际注释宿主。')
    }
    return { blockId: marker.blockId, offset: marker.offset, noteReferenceCount: marker.noteReferenceCount, bodyMarkerCount: marker.bodyMarkerCount }
  }
  validateDocumentNoteBodyMarkerSource(change.source)
  const host = documentStoredBlockHosts(model).find(entry => entry.host.kind === DocHostKind.Note && entry.host.noteKind === change.noteKind && entry.host.noteId === change.noteId)
  let block: DocumentBlock | undefined
  const visit = (items: DocumentBlock[]) => { for (const item of items) {
    if (item.id === change.anchor.blockId) block = item
    for (const children of documentBlockChildContainers(item)) visit(children)
  } }
  if (host) visit(host.blocks)
  if (!block) throw new RangeError('已删除正文标记的恢复段落不存在。')
  if (!isDocumentTextBoundary(runText(block.runs), change.anchor.offset)) throw new RangeError('已删除正文标记的恢复位置不是 UTF-16 文字边界。')
  assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(block.runs), change.anchor.offset, change.anchor.noteReferenceCount)
  documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(block)?.markers ?? [], change.anchor.offset,
    change.anchor.noteReferenceCount, change.anchor.bodyMarkerCount, false)
  return change.anchor
}

/** Text changes rebase a marker's zero-width boundary; a genuine relocation or
 * replacement is recorded as separate removal/addition with independent IDs. */
export function reconcileDocumentBodyMarkerRevisions(before: DocumentModel, after: DocumentModel,
  pending: readonly DocumentBodyMarkerRevision[], tracking: boolean,
  actor: { userId: string; author?: string; date?: string; protected?: boolean },
  map: (point: DocumentBodyMarkerAnchor) => { anchor: DocumentBodyMarkerAnchor; structural: boolean },
  ownedBlocks: ReadonlySet<string> = new Set()): DocumentBodyMarkerRevision[] {
  if (!tracking && !pending.length) return []
  const old = documentBodyMarkerRecords(before), current = documentBodyMarkerRecords(after)
  const mapAnchor = (point: DocumentBodyMarkerAnchor): DocumentBodyMarkerAnchor => {
    const { anchor: mapped, structural } = map(point)
    if (structural) return mapped
    const prior = new Set([...old].filter(([, marker]) => marker.blockId === point.blockId && marker.bodyMarkerCount < point.bodyMarkerCount).map(([id]) => id))
    let count = 0
    for (const [id, marker] of current) if (marker.blockId === mapped.blockId) {
      const order = compareDocumentNoteBoundaries(marker.offset, marker.noteReferenceCount, mapped.offset, mapped.noteReferenceCount)
      if (order < 0 || order === 0 && prior.has(id)) count++
    }
    return { ...mapped, bodyMarkerCount: count }
  }
  const result: DocumentBodyMarkerRevision[] = [], owned = new Set<string>()
  for (const change of pending) {
    documentBodyMarkerRevisionAnchor(before, change, old)
    if (change.kind === DocRevisionKind.Deletion) {
      const next = { ...change, anchor: mapAnchor(change.anchor) }
      documentBodyMarkerRevisionAnchor(after, next, current); result.push(next); continue
    }
    if (owned.has(change.markerId)) throw new RangeError('正文标记被多条插入修订拥有。')
    owned.add(change.markerId)
    const marker = current.get(change.markerId)
    if (actor.protected && (change.authorId ?? change.author) !== actor.userId) {
      const previous = old.get(change.markerId)!, expected = mapAnchor(previous)
      if (!marker || marker.blockId !== expected.blockId || marker.offset !== expected.offset || marker.noteReferenceCount !== expected.noteReferenceCount
        || marker.noteKind !== previous.noteKind || marker.noteId !== previous.noteId || !equivalentModelData(marker.marker.source, previous.marker.source)) {
        throw new Error('文档仅允许记录修订，不能删除或覆盖其他作者尚待接受的正文标记。')
      }
    }
    if (marker) result.push({ ...change, blockId: marker.blockId, noteKind: marker.noteKind, noteId: marker.noteId })
  }
  if (!tracking) return result
  const common = (entry: MarkerRecord) => ({ id: documentId('revision'), noteKind: entry.noteKind, noteId: entry.noteId,
    markerId: entry.marker.id, author: actor.author || actor.userId, authorId: actor.userId, date: actor.date ?? new Date().toISOString() })
  for (const [id, previous] of old) {
    if (owned.has(id) || ownedBlocks.has(previous.blockId)) continue
    const marker = current.get(id), anchor = mapAnchor(previous)
    if (marker && marker.noteKind === previous.noteKind && marker.noteId === previous.noteId
      && marker.blockId === anchor.blockId && marker.offset === anchor.offset && marker.noteReferenceCount === anchor.noteReferenceCount
      && equivalentModelData(marker.marker.source, previous.marker.source)) continue
    const deletion: DocumentBodyMarkerRevision = { ...common(previous), kind: 'deletion', anchor,
      source: cloneModel(previous.marker.source) }
    documentBodyMarkerRevisionAnchor(after, deletion, current); result.push(deletion)
    if (marker) {
      // The restored old symbol and the new symbol must be independently rejectable.
      marker.marker.id = documentId('note-body-marker')
      current.delete(id); current.set(marker.marker.id, marker)
    }
  }
  for (const [id, marker] of current) {
    if (old.has(id) || owned.has(id) || ownedBlocks.has(marker.blockId)) continue
    result.push({ ...common(marker), kind: 'insertion', blockId: marker.blockId })
  }
  return result
}

export function compareDocumentBodyMarkerAnchors(a: DocumentBodyMarkerAnchor, b: DocumentBodyMarkerAnchor): number {
  return compareDocumentNoteBoundaries(a.offset, a.noteReferenceCount, b.offset, b.noteReferenceCount) || a.bodyMarkerCount - b.bodyMarkerCount
}
