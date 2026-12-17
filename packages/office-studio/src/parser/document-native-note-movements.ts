import { DocNoteKind } from '../domain/document-kinds'
import type { DocumentModel } from '../domain/model'
import type { DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import type { DocumentBodyMarkerAnchor } from '../features/document/model/document-body-marker-revisions'
import type { DocumentNoteMovementRevision, DocumentNoteMoveSource } from '../features/document/model/document-note-movements'
import type { DocumentNoteReferenceRecord } from '../features/document/notes/document-note-references'
import { record } from './validation'

export type ImportedNoteMoveSide = {
  group: string
  id: string
  native: unknown
  author: string
  date?: string
} & ({
  side: 'from'
  note: Pick<DocumentNoteMoveSource, 'noteKind' | 'noteId' | 'reference'>
  origin: DocumentBodyMarkerAnchor
  host?: DocumentAuxiliaryBlockHost
} | {
  side: 'to'
  reference: DocumentNoteReferenceRecord
  customMark: unknown
})

export function nativeDocumentNoteMoveGroup(revision: Record<string, unknown>): string | undefined {
  if (revision.kind !== 'move_from' && revision.kind !== 'move_to' || typeof revision.moveName !== 'string'
    || !revision.moveName.trim() || revision.moveName.length > 1024 || /[\u0000-\u001f\u007f]/u.test(revision.moveName)
    || !Array.isArray(revision.sourceRefs) || revision.sourceRefs.length !== 1) return
  const source = record(revision.sourceRefs[0])
  if (typeof source.partName !== 'string' || typeof source.story !== 'string') return
  // w:name pairs the ranges across the package. Reused names produce more
  // than two candidates below and stay unresolved instead of being guessed.
  return JSON.stringify([revision.moveName])
}

/** Pair only pure native reference moves. Source-only and mixed range
 * variants retain their original evidence through the unresolved pipeline. */
export function pairImportedDocumentNoteMoves(model: DocumentModel, sides: readonly ImportedNoteMoveSide[], nativeCounts: ReadonlyMap<string, number>,
  seen: Set<string>): { movements: DocumentNoteMovementRevision[]; promoted: ImportedNoteMoveSide[]; unsupported: ImportedNoteMoveSide[] } {
  const grouped = new Map<string, ImportedNoteMoveSide[]>()
  for (const side of sides) {
    const entries = grouped.get(side.group) ?? []
    entries.push(side); grouped.set(side.group, entries)
  }
  const movements: DocumentNoteMovementRevision[] = [], promoted: ImportedNoteMoveSide[] = [], unsupported: ImportedNoteMoveSide[] = []
  const movedNotes = new Set<string>()
  for (const [group, entries] of grouped) {
    const from = entries.find(entry => entry.side === 'from'), to = entries.find(entry => entry.side === 'to')
    const noteId = to?.reference.note.id, kind = to?.reference.kind, owner = JSON.stringify([kind, noteId])
    const note = kind === DocNoteKind.Footnote ? model.footnotes?.[noteId!] : model.endnotes?.[noteId!]
    const source = record(note?.metadata?.officeNoteSource)
    if (!from || !to || entries.length !== 2 || nativeCounts.get(group) !== 2 || from.id === to.id
      || entries.some(entry => seen.has(entry.id)) || movedNotes.has(owner)
      || from.note.noteKind !== kind || from.note.noteId !== noteId || source.nativeId !== Number(noteId)
      || record(from.note.reference.metadata?.noteReference).customMark !== to.customMark
      || from.author !== to.author || from.date !== to.date
      || to.reference.linked || !to.reference.point) {
      unsupported.push(...entries); continue
    }
    for (const entry of entries) seen.add(entry.id)
    movedNotes.add(owner); promoted.push(...entries)
    movements.push({ ...from.note, id: from.id, from: from.origin, ...(from.host ? { host: from.host } : {}),
      author: from.author, date: from.date, blockId: to.reference.block.id, referenceRunId: to.reference.run.id })
  }
  return { movements, promoted, unsupported }
}
