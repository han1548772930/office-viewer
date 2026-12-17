import { DocHostKind, DocRevisionKind, documentNotesByKind, isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentId } from './document-model'
import { documentStoredBlockHosts } from './document-block-host'
import { documentBlockChildContainers } from './document-structural-blocks'
import { documentNoteReferenceRecords, type DocumentNoteReferenceRecord } from '../notes/document-note-references'

/** The reference and the entire owned note graph form one structural change.
 * Generated reference labels are never stored as deleted/inserted plain text. */
export interface DocumentNoteInsertionRevision {
  id: string
  kind: 'insertion'
  noteKind: 'footnote' | 'endnote'
  noteId: string
  blockId: string
  referenceRunId: string
  author: string
  authorId?: string
  date?: string
}

const key = (kind: string, id: string) => JSON.stringify([kind, id])
const records = (model: DocumentModel) => new Map(documentNoteReferenceRecords(model).map(reference => [key(reference.kind, reference.note.id), reference]))

export function assertDocumentNoteInsertionRevision(change: DocumentNoteInsertionRevision): void {
  if (!change || change.kind !== DocRevisionKind.Insertion || !isDocumentNoteKind(change.noteKind)
    || [change.id, change.noteId, change.blockId, change.referenceRunId].some(value => typeof value !== 'string' || !value.trim() || value.length > 4096)
    || typeof change.author !== 'string' || change.author.length > 1024 || /[\u0000-\u001f\u007f]/u.test(change.author)
    || change.date !== undefined && (typeof change.date !== 'string' || change.date.length > 64 || /[\u0000-\u001f\u007f]/u.test(change.date))) {
    throw new TypeError('注释插入修订的身份、类型或作者无效。')
  }
}

export function documentNoteRevisionReference(model: DocumentModel, change: DocumentNoteInsertionRevision): DocumentNoteReferenceRecord {
  assertDocumentNoteInsertionRevision(change)
  const reference = records(model).get(key(change.noteKind, change.noteId))
  if (!reference?.point || reference.linked || reference.block.id !== change.blockId || reference.run.id !== change.referenceRunId) {
    throw new RangeError('注释插入修订失去了唯一的真实引用宿主。')
  }
  return reference
}

export function reconcileDocumentNoteInsertions(before: DocumentModel, after: DocumentModel,
  pending: readonly DocumentNoteInsertionRevision[], tracking: boolean, actor: { userId: string; author?: string; date?: string }): DocumentNoteInsertionRevision[] {
  if (!pending.length && !tracking) return []
  if (!pending.length && ![before, after].some(model => Object.keys(model.footnotes ?? {}).length || Object.keys(model.endnotes ?? {}).length)) return []
  const old = records(before), current = records(after), result: DocumentNoteInsertionRevision[] = []
  const owned = new Set<string>()
  for (const change of pending) {
    assertDocumentNoteInsertionRevision(change)
    const identity = key(change.noteKind, change.noteId), previous = old.get(identity)
    if (change.kind !== DocRevisionKind.Insertion || owned.has(identity) || !previous || previous.block.id !== change.blockId || previous.run.id !== change.referenceRunId) {
      throw new RangeError('待定注释插入修订的来源身份无效。')
    }
    owned.add(identity)
    const reference = current.get(identity)
    // Removing an unaccepted insertion cancels that entire inserted entity.
    if (!reference) {
      if (documentNotesByKind(after, change.noteKind)?.[change.noteId]) throw new RangeError('待定注释不能保留无宿主的孤立正文。')
      continue
    }
    result.push({ ...change, blockId: reference.block.id, referenceRunId: reference.run.id })
  }
  if (!tracking) return result
  for (const [identity, reference] of current) {
    if (old.has(identity) || owned.has(identity)) continue
    const parent = reference.host?.kind === DocHostKind.Note ? key(reference.host.noteKind, reference.host.noteId) : undefined
    if (parent && !old.has(parent)) continue
    if (!reference.point || reference.linked) throw new RangeError('新增注释修订需要可定位的真实引用宿主。')
    result.push({ id: documentId('revision'), kind: 'insertion', noteKind: reference.kind, noteId: reference.note.id,
      blockId: reference.block.id, referenceRunId: reference.run.id, author: actor.author || actor.userId,
      authorId: actor.userId, date: actor.date ?? new Date().toISOString() })
  }
  return result
}

/** Rejecting a parent insertion also removes revisions in its note descendants. */
export function documentNoteRevisionDescendants(model: DocumentModel, change: DocumentNoteInsertionRevision): { notes: Set<string>; blocks: Set<string> } {
  documentNoteRevisionReference(model, change)
  return documentNoteOwnedGraph(model, change.noteKind, change.noteId)
}

export function documentNoteOwnedGraph(model: DocumentModel, kind: 'footnote' | 'endnote', id: string): { notes: Set<string>; blocks: Set<string> } {
  const notes = new Set([key(kind, id)]), references = documentNoteReferenceRecords(model)
  let progress = true
  while (progress) {
    progress = false
    for (const reference of references) if (reference.host?.kind === DocHostKind.Note && notes.has(key(reference.host.noteKind, reference.host.noteId))) {
      const identity = key(reference.kind, reference.note.id)
      if (!notes.has(identity)) { notes.add(identity); progress = true }
    }
  }
  const blocks = new Set<string>()
  const visit = (items: DocumentModel['blocks']) => { for (const block of items) {
    blocks.add(block.id); for (const children of documentBlockChildContainers(block)) visit(children)
  } }
  for (const entry of documentStoredBlockHosts(model)) if (entry.host.kind === DocHostKind.Note && notes.has(key(entry.host.noteKind, entry.host.noteId))) visit(entry.blocks)
  return { notes, blocks }
}

export function documentNoteRevisionBelongsTo(change: DocumentNoteInsertionRevision, notes: ReadonlySet<string>): boolean {
  return notes.has(key(change.noteKind, change.noteId))
}
