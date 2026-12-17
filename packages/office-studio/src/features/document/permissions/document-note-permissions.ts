import { DOCUMENT_NOTE_KINDS, DocHostKind, DocNoteKind, documentNotesByKind } from '../../../domain/document-kinds'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBlockHostId, type DocumentNoteDecorationHost } from '../model/document-block-host'
import { documentDefaultStyle } from '../model/document-default-style'
import { createRun } from '../model/document-model'
import { documentStoryParagraphs } from '../model/document-story'
import { migrateDocumentStoryBlocks } from '../model/document-story-blocks'
import { documentNoteReferenceRecords } from '../notes/document-note-references'
import type { DocumentNoteKind } from '../notes/document-note-types'
import { DEFAULT_DOCUMENT_SECTION_ID, documentSectionIds } from '../services/section-header-footer'
import { addInlineDrawingPermissionTargets, permissionTargetsForBlock, permissionTargetsForChangedBlocks, type DocumentPermissionTarget } from './document-permissions'
import { documentModelForBlockHost } from '../services/document-block-host'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentRevisionState } from '../model/document-revisions'
import type { DocumentNoteDeletionRevision } from '../model/document-note-deletions'
import type { DocumentNoteMovementRevision } from '../model/document-note-movements'
import { documentNoteRevisionArchivedBlock, documentNoteRevisionArchiveOwners } from '../model/document-note-revision-archives'

export function documentNoteMovementPermissionTargets(model: DocumentModel, move: DocumentNoteMovementRevision): DocumentPermissionTarget[] {
  const archived = documentNoteRevisionArchivedBlock(model, move.from.blockId)
  const destination = documentNoteRevisionArchiveOwners(documentRevisionState(model).noteDeletions ?? []).find(owner =>
    owner.deletion.archive.notes.some(entry => entry.kind === move.noteKind && entry.note.id === move.noteId))
  return [...documentNotePermissionTargets(model, move.noteKind, move.noteId), ...permissionTargetsForBlock(model, move.from.blockId),
    ...permissionTargetsForBlock(model, move.blockId), ...(archived?.root.archive.permissionTargets ?? []),
    ...(destination?.root.archive.permissionTargets ?? []), { scope: 'paragraph', id: move.from.blockId },
    { scope: 'entity', id: documentBlockHostId({ kind: 'note', noteKind: move.noteKind, noteId: move.noteId }) }]
}

export function documentNoteDeletionPermissionTargets(model: DocumentModel, change: DocumentNoteDeletionRevision): DocumentPermissionTarget[] {
  const own = documentNoteRevisionArchiveOwners([change]), blocks = new Set(own.flatMap(owner => owner.deletion.archive.blockIds))
  const state = documentRevisionState(model), saved = documentNoteRevisionArchiveOwners(state.noteDeletions ?? [])
  const moves = [...state.noteMoves ?? [], ...saved.flatMap(owner => owner.deletion.archive.revisions.noteMoves ?? [])]
    .filter(move => blocks.has(move.from.blockId) || own.some(owner => owner.deletion.archive.revisions.noteMoves?.some(entry => entry.id === move.id)))
  return [...permissionTargetsForBlock(model, change.anchor.blockId), ...change.archive.permissionTargets,
    ...change.archive.notes.map(({ kind, note }) => ({ scope: 'entity' as const, id: documentBlockHostId({ kind: 'note', noteKind: kind, noteId: note.id }) })),
    ...change.archive.blockIds.map(id => ({ scope: 'paragraph' as const, id })),
    ...moves.flatMap(move => documentNoteMovementPermissionTargets(model, move))]
}

/** Accepting a removal can change only metadata. Replaying that decision still
 * requires the removed note's permission scopes as well as the live anchor. */
export function permissionTargetsForChangedNoteRevisions(before: DocumentModel, after: DocumentModel): DocumentPermissionTarget[] {
  const old = new Map((documentRevisionState(before).noteDeletions ?? []).map(change => [change.id, change]))
  const current = new Map((documentRevisionState(after).noteDeletions ?? []).map(change => [change.id, change]))
  const result = new Map<string, DocumentPermissionTarget>()
  for (const id of new Set([...old.keys(), ...current.keys()])) {
    const left = old.get(id), right = current.get(id)
    if (equivalentModelData(left, right, ['anchor'])) continue
    for (const target of [...(left ? documentNoteDeletionPermissionTargets(before, left) : []),
      ...(right ? documentNoteDeletionPermissionTargets(after, right) : [])]) result.set(`${target.scope}:${target.id}`, target)
  }
  const previousMoves = new Map((documentRevisionState(before).noteMoves ?? []).map(change => [change.id, change]))
  const currentMoves = new Map((documentRevisionState(after).noteMoves ?? []).map(change => [change.id, change]))
  for (const id of new Set([...previousMoves.keys(), ...currentMoves.keys()])) {
    const left = previousMoves.get(id), right = currentMoves.get(id)
    if (equivalentModelData(left, right, ['from', 'blockId', 'referenceRunId'])) continue
    for (const target of [...(left ? documentNoteMovementPermissionTargets(before, left) : []),
      ...(right ? documentNoteMovementPermissionTargets(after, right) : [])]) result.set(`${target.scope}:${target.id}`, target)
  }
  return [...result.values()]
}

/** Separators are document settings but retain paragraph, entity and nested-table permissions. */
export function documentNoteDecorationPermissionTargets(model: DocumentModel, host: DocumentNoteDecorationHost): DocumentPermissionTarget[] {
  const scoped = documentModelForBlockHost(model, host), result = new Map<string, DocumentPermissionTarget>()
  const add = (target: DocumentPermissionTarget) => { result.set(`${target.scope}:${target.id}`, target) }
  add({ scope: 'entity', id: documentBlockHostId(host) })
  for (const id of documentSectionIds(model)) add({ scope: 'section', id })
  visitDocumentBlocks(scoped.blocks, block => {
    for (const target of permissionTargetsForBlock(scoped, block.id)) add(target)
    addInlineDrawingPermissionTargets(scoped, block, 0, Number.POSITIVE_INFINITY, result)
  })
  return [...result.values()]
}

/** A note addresses its actual reference, entity, full body and imported nested note resources. */
export function documentNotePermissionTargets(model: DocumentModel, kind: DocumentNoteKind, id: string): DocumentPermissionTarget[] {
  const references = documentNoteReferenceRecords(model), result = new Map<string, DocumentPermissionTarget>()
  const add = (target: DocumentPermissionTarget) => { result.set(`${target.scope}:${target.id}`, target) }
  const pending = [{ kind, id }], visited = new Set<string>(), defaults = documentDefaultStyle(model)
  while (pending.length) {
    const current = pending.pop()!, key = `${current.kind}:${current.id}`
    if (visited.has(key)) continue
    visited.add(key)
    const note = documentNotesByKind(model, current.kind)?.[current.id]
    if (!note) continue
    const host = { kind: 'note' as const, noteKind: current.kind, noteId: current.id }
    const reference = references.find(reference => reference.kind === current.kind && reference.note.id === current.id)
    const sectionId = reference?.sectionId ?? DEFAULT_DOCUMENT_SECTION_ID
    add({ scope: 'entity', id: documentBlockHostId(host) }); add({ scope: 'section', id: sectionId })
    if (reference) for (const target of permissionTargetsForBlock(model, reference.block.id)) add(target)
    const legacy = note.content ?? { runs: [createRun(note.text, defaults.text)], paragraphs: documentStoryParagraphs(note.text, defaults.paragraph) }
    const content = migrateDocumentStoryBlocks(cloneModel(legacy), [], host, defaults)
    const scoped = { ...model, blocks: content.blocks!, metadata: { ...model.metadata, documentEditingBlockHost: host, documentEditingSectionId: sectionId } }
    visitDocumentBlocks(scoped.blocks, block => {
      for (const target of permissionTargetsForBlock(scoped, block.id)) add(target)
      addInlineDrawingPermissionTargets(scoped, block, 0, Number.POSITIVE_INFINITY, result)
    })
    for (const nested of references) if (nested.host?.kind === DocHostKind.Note && nested.host.noteKind === current.kind && nested.host.noteId === current.id) pending.push({ kind: nested.kind, id: nested.note.id })
  }
  return [...result.values()]
}

/** Generated numbering and settings participate even when only an entity property changes. */
export function documentNoteMutationPermissionTargets(before: DocumentModel, after: DocumentModel): DocumentPermissionTarget[] {
  const result = new Map(permissionTargetsForChangedBlocks(before, after).map(target => [`${target.scope}:${target.id}`, target]))
  const add = (target: DocumentPermissionTarget) => { result.set(`${target.scope}:${target.id}`, target) }
  for (const kind of DOCUMENT_NOTE_KINDS) {
    const property = kind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'
    for (const id of new Set([...Object.keys(before[property] ?? {}), ...Object.keys(after[property] ?? {})])) {
      if (JSON.stringify(before[property]?.[id]) === JSON.stringify(after[property]?.[id])) continue
      for (const model of [before, after]) for (const target of documentNotePermissionTargets(model, kind, id)) add(target)
    }
  }
  if (JSON.stringify(before.noteSettings) !== JSON.stringify(after.noteSettings)) {
    for (const id of new Set([...documentSectionIds(before), ...documentSectionIds(after)])) add({ scope: 'section', id })
  }
  for (const id of new Set([...documentSectionIds(before), ...documentSectionIds(after)])) {
    const setup = (model: DocumentModel) => id === DEFAULT_DOCUMENT_SECTION_ID ? model.sectionSetup : model.blocks.find(block => block.id === id)?.sectionBreak?.setup
    const previous = setup(before), next = setup(after)
    if (JSON.stringify(previous?.noteProperties) !== JSON.stringify(next?.noteProperties) || previous?.suppressEndnotes !== next?.suppressEndnotes) add({ scope: 'section', id })
  }
  return [...result.values()]
}
