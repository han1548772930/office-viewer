import { DocRevisionKind, documentNotesByKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentId, runText, textTargets, blockAtPoint } from '../model/document-model'
import { documentBodyMarkerRevisionAnchor, type DocumentBodyMarkerAnchor, type DocumentBodyMarkerRevision } from '../model/document-body-marker-revisions'
import { documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { documentComparisonSpans } from './document-review-diff'
import { documentComparisonNoteReferences } from './document-review-comparison-notes'
import { assertDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentNotePermissionTargets } from '../permissions/document-note-permissions'

type References = ReturnType<typeof documentComparisonNoteReferences>
const failure = () => new RangeError('正文标记修订不能可靠映射到目标注释段落。')

function paragraphs(model: DocumentModel, kind: 'footnote' | 'endnote', id: string): DocumentBlock[] {
  const blocks = documentNotesByKind(model, kind)?.[id]?.content?.blocks
  if (!blocks) throw failure()
  const scoped = { blocks }
  return textTargets(scoped).map(point => blockAtPoint(scoped, point)!)
}

/** Map only the text between the same structural neighbors. Native labels and
 * body decorations never participate in the character alignment matrix. */
function mapAnchor(before: DocumentBlock, after: DocumentBlock, anchor: DocumentBodyMarkerAnchor,
  spend: (cells: number) => void): DocumentBodyMarkerAnchor {
  const interval = (block: DocumentBlock) => {
    const references = documentNoteReferenceOffsets(block.runs), markers = documentNoteBodyMarkerCollection(block)?.markers ?? []
    if (anchor.noteReferenceCount > references.length || anchor.bodyMarkerCount > markers.length) throw failure()
    const start = Math.max(references[anchor.noteReferenceCount - 1]?.endOffset ?? 0, markers[anchor.bodyMarkerCount - 1]?.offset ?? 0)
    const end = Math.min(references[anchor.noteReferenceCount]?.startOffset ?? Infinity, markers[anchor.bodyMarkerCount]?.offset ?? Infinity, runText(block.runs).length)
    if (start > end) throw failure()
    return { start, end, text: runText(block.runs).slice(start, end) }
  }
  const a = interval(before), b = interval(after), offset = anchor.offset - a.start
  if (offset < 0 || offset > a.text.length) throw failure()
  let mapped = offset
  for (const edit of documentComparisonSpans(a.text, b.text, 'character', spend)) {
    if (offset < edit.beforeStart) break
    if (offset > edit.beforeEnd || offset === edit.beforeEnd && edit.beforeStart < edit.beforeEnd) mapped = offset + edit.afterEnd - edit.beforeEnd
    else { mapped = edit.afterStart; break }
  }
  return { ...anchor, blockId: after.id, offset: b.start + mapped }
}

export function compareDocumentBodyMarkerRevisions(before: DocumentModel, after: DocumentModel, incoming: DocumentModel,
  original: readonly DocumentBodyMarkerRevision[], source: readonly DocumentBodyMarkerRevision[], left: References, right: References,
  combine: boolean, permission: DocumentPermissionContext): DocumentBodyMarkerRevision[] {
  const result: DocumentBodyMarkerRevision[] = [], destination = new Map([...left.notes.values()].map(note => [note.key, note]))
  let cells = 0
  const spend = (count: number) => { cells += count; if (cells > 4_000_000) throw new RangeError('正文标记修订映射超过比较预算。') }
  const authorize = (change: DocumentBodyMarkerRevision) => {
    const targets = documentNotePermissionTargets(after, change.noteKind, change.noteId)
    assertDocumentPermission(after.permissionRules ?? [], permission, 'view', targets)
    assertDocumentPermission(after.permissionRules ?? [], permission, 'edit', targets)
  }
  for (const change of original) {
    const anchor = documentBodyMarkerRevisionAnchor(before, change)
    if (!combine) { authorize(change); continue }
    if (change.kind === DocRevisionKind.Insertion) { documentBodyMarkerRevisionAnchor(after, change); result.push(change); continue }
    const from = paragraphs(before, change.noteKind, change.noteId).find(block => block.id === anchor.blockId)
    const to = paragraphs(after, change.noteKind, change.noteId).find(block => block.id === anchor.blockId)
    if (!from || !to) throw failure()
    const mapped = { ...change, anchor: mapAnchor(from, to, anchor, spend) }
    documentBodyMarkerRevisionAnchor(after, mapped); result.push(mapped)
  }
  if (!combine) return result
  for (const change of source) {
    const anchor = documentBodyMarkerRevisionAnchor(incoming, change)
    const identity = right.notes.get(JSON.stringify([change.noteKind, change.noteId])), target = identity && destination.get(identity.key)
    if (!target) throw failure()
    const from = paragraphs(incoming, change.noteKind, change.noteId), to = paragraphs(after, target.kind, target.note.id)
    const index = from.findIndex(block => block.id === anchor.blockId), sourceBlock = from[index], block = to[index]
    if (!sourceBlock || !block || from.length !== to.length) throw failure()
    let mapped: DocumentBodyMarkerRevision
    const common = { ...cloneModel(change), id: documentId('revision'), noteKind: target.kind, noteId: target.note.id }
    if (change.kind === DocRevisionKind.Insertion) {
      const marker = documentNoteBodyMarkerCollection(block)?.markers[anchor.bodyMarkerCount]
      if (!marker) throw failure()
      mapped = { ...common, kind: 'insertion', blockId: block.id, markerId: marker.id }
    } else mapped = { ...common, kind: 'deletion', markerId: documentId('note-body-marker'), source: cloneModel(change.source),
      anchor: mapAnchor(sourceBlock, block, anchor, spend) }
    documentBodyMarkerRevisionAnchor(after, mapped)
    const existing = result.find(previous => previous.kind === mapped.kind && previous.noteKind === mapped.noteKind && previous.noteId === mapped.noteId
      && (previous.kind === DocRevisionKind.Insertion && mapped.kind === DocRevisionKind.Insertion ? previous.markerId === mapped.markerId
        : previous.kind === DocRevisionKind.Deletion && mapped.kind === DocRevisionKind.Deletion && equivalentModelData(previous.anchor, mapped.anchor) && equivalentModelData(previous.source, mapped.source)))
    if (existing) {
      if (existing.author !== mapped.author || existing.authorId !== mapped.authorId || existing.date !== mapped.date) throw new Error('正文标记修订的作者来源冲突，未应用合并。')
      continue
    }
    authorize(mapped); result.push(mapped)
  }
  return result
}
