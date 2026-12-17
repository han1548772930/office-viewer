import { DOCUMENT_NOTE_KINDS, DocHostKind, documentNotesByKind, isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import type { DocumentDrawingHost } from '../../../domain/document-shapes'
import { documentBlockAncestry } from './document-model'
import type { DocumentStoryKey } from './document-story'
import { documentDormantNoteDecorationHost, documentDormantNoteDecorations, DOCUMENT_NOTE_DECORATION_HOST_KEYS } from './document-note-decoration-host'

export interface DocumentNoteDecorationHost extends Extract<DocumentDrawingHost, { kind: typeof DocHostKind.NoteDecoration }> {}

/** A transient editing address, never an alternate persisted document body. */
export type DocumentAuxiliaryBlockHost = DocumentDrawingHost

export function documentBlockHostId(host: DocumentAuxiliaryBlockHost): string {
  if (host.kind === DocHostKind.Story) return `${host.sectionId}:${host.story}`
  if (host.kind === DocHostKind.Note) return `${host.noteKind}:${host.noteId}`
  return `${DocHostKind.NoteDecoration}:${host.noteKind}:${host.decoration}:${host.dormantIndex ?? 'active'}`
}

export function sameDocumentBlockHost(left?: DocumentAuxiliaryBlockHost, right?: DocumentAuxiliaryBlockHost): boolean {
  if (!left || !right) return left === right
  switch (left.kind) {
    case DocHostKind.Story:
      return right.kind === left.kind && left.sectionId === right.sectionId && left.story === right.story
    case DocHostKind.Note:
      return right.kind === left.kind && left.noteKind === right.noteKind && left.noteId === right.noteId
    case DocHostKind.NoteDecoration:
      return right.kind === left.kind && left.noteKind === right.noteKind
        && left.decoration === right.decoration && left.dormantIndex === right.dormantIndex
  }
}

/** Stored hosts only. Resolved linked stories use their source IDs and never duplicate block ownership. */
export function documentStoredBlockHosts(model: DocumentModel): Array<{ host: DocumentAuxiliaryBlockHost; blocks: DocumentBlock[] }> {
  const result: Array<{ host: DocumentAuxiliaryBlockHost; blocks: DocumentBlock[] }> = []
  for (const [sectionId, section] of Object.entries(model.sectionHeaderFooters ?? {})) {
    for (const [story, content] of Object.entries(section.storyContent ?? {})) {
      if (content?.blocks) result.push({ host: { kind: 'story', sectionId, story: story as DocumentStoryKey }, blocks: content.blocks })
    }
  }
  for (const noteKind of DOCUMENT_NOTE_KINDS) {
    const notes = documentNotesByKind(model, noteKind)
    for (const [noteId, note] of Object.entries(notes ?? {})) {
      if (note.content?.blocks) result.push({ host: { kind: 'note', noteKind, noteId }, blocks: note.content.blocks })
    }
    for (const decoration of DOCUMENT_NOTE_DECORATION_HOST_KEYS) {
      const content = model.noteSettings?.[noteKind]?.[decoration]
      if (content?.blocks) result.push({ host: { kind: 'noteDecoration', noteKind, decoration }, blocks: content.blocks })
    }
    for (const [index, content] of documentDormantNoteDecorations(model, noteKind).entries()) {
      const host = documentDormantNoteDecorationHost(model, noteKind, index)
      if (content.blocks) result.push({ host, blocks: content.blocks })
    }
  }
  return result
}

export function documentBlockHostForId(model: DocumentModel, blockId: string): DocumentAuxiliaryBlockHost | undefined {
  return documentStoredBlockHosts(model).find(entry => documentBlockAncestry({ blocks: entry.blocks }, blockId))?.host
}

/** Only scope adapters add this marker; committing a scope must not copy it into document metadata. */
export function documentEditingBlockHost(model: DocumentModel): DocumentAuxiliaryBlockHost | undefined {
  const value = model.metadata?.documentEditingBlockHost
  if (!value || typeof value !== 'object' || Array.isArray(value)) return undefined
  const host = value as DocumentAuxiliaryBlockHost
  if (host.kind === DocHostKind.Story) {
    return typeof host.sectionId === 'string' && typeof host.story === 'string' ? host : undefined
  }
  if (!isDocumentNoteKind(host.noteKind)) return undefined
  if (host.kind === DocHostKind.Note) return typeof host.noteId === 'string' ? host : undefined
  if (host.kind !== DocHostKind.NoteDecoration || !DOCUMENT_NOTE_DECORATION_HOST_KEYS.includes(host.decoration)) return undefined
  const index = host.dormantIndex
  return index === undefined || Number.isSafeInteger(index) && index >= 0 ? host : undefined
}
