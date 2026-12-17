import { DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import type { DocumentAuxiliaryBlockHost } from './document-block-host'
import type { DocumentNoteDeletionRevision } from './document-note-deletions'
import type { DocumentNoteMovementRevision } from './document-note-movements'
import type { DocumentNoteInsertionRevision } from './document-note-revisions'
import type { DocumentRevisionState, DocumentRevisionTarget } from './document-revisions'
import { documentBlockAncestry, textTargets } from './document-model'

export interface DocumentNoteRevisionArchiveOwner {
  root: DocumentNoteDeletionRevision
  deletion: DocumentNoteDeletionRevision
  /** Outer owners must be restored before an inner deletion can be edited. */
  chain: DocumentNoteDeletionRevision[]
}

/** Deleted graphs have one owner. They are retained resources of the same
 * document, rather than another live note collection or editing engine. */
export function documentNoteRevisionArchiveOwners(deletions: readonly DocumentNoteDeletionRevision[]): DocumentNoteRevisionArchiveOwner[] {
  const result: DocumentNoteRevisionArchiveOwner[] = [], seen = new Set<string>()
  const visit = (items: readonly DocumentNoteDeletionRevision[], chain: DocumentNoteDeletionRevision[]) => {
    if (chain.length >= 256) throw new RangeError('注释删除归档超过嵌套预算。')
    for (const deletion of items) {
      if (seen.has(deletion.id)) throw new RangeError('注释删除归档身份被多个位置使用。')
      seen.add(deletion.id)
      if (seen.size > 20_000) throw new RangeError('注释删除归档超过修订预算。')
      const owners = [...chain, deletion]
      result.push({ root: owners[0]!, deletion, chain: owners })
      visit(deletion.archive.revisions.noteDeletions ?? [], owners)
    }
  }
  visit(deletions, [])
  return result
}

export interface DocumentNoteRevisionArchivedMovement extends DocumentNoteRevisionArchiveOwner { move: DocumentNoteMovementRevision }

export function documentNoteRevisionArchivedMovements(model: DocumentModel): DocumentNoteRevisionArchivedMovement[] {
  const state = model.metadata?.documentRevisions as DocumentRevisionState | undefined
  const ids = new Set((state?.noteMoves ?? []).map(move => move.id)), result: DocumentNoteRevisionArchivedMovement[] = []
  for (const owner of documentNoteRevisionArchiveOwners(state?.noteDeletions ?? [])) for (const move of owner.deletion.archive.revisions.noteMoves ?? []) {
    if (ids.has(move.id)) throw new RangeError('注释移动修订被多个活跃或归档位置使用。')
    ids.add(move.id); result.push({ ...owner, move })
  }
  return result
}

export interface DocumentNoteRevisionArchivedInsertion extends DocumentNoteRevisionArchiveOwner { insertion: DocumentNoteInsertionRevision }

export function documentNoteRevisionArchivedInsertions(model: DocumentModel): DocumentNoteRevisionArchivedInsertion[] {
  const state = model.metadata?.documentRevisions as DocumentRevisionState | undefined
  const ids = new Set((state?.notes ?? []).map(insertion => insertion.id)), result: DocumentNoteRevisionArchivedInsertion[] = []
  for (const owner of documentNoteRevisionArchiveOwners(state?.noteDeletions ?? [])) for (const insertion of owner.deletion.archive.revisions.notes ?? []) {
    if (ids.has(insertion.id)) throw new RangeError('注释插入修订被多个活跃或归档位置使用。')
    ids.add(insertion.id); result.push({ ...owner, insertion })
  }
  return result
}

/** Return only the enclosing chain. A nested deletion is itself the requested
 * decision, so its parent is restored while that deletion remains pending. */
export function documentNoteRevisionArchiveOwnerForRevision(model: DocumentModel, id: string): DocumentNoteRevisionArchiveOwner | undefined {
  let found: DocumentNoteRevisionArchiveOwner | undefined
  const state = model.metadata?.documentRevisions as DocumentRevisionState | undefined
  for (const owner of documentNoteRevisionArchiveOwners(state?.noteDeletions ?? [])) {
    const saved = owner.deletion.archive.revisions
    const matches = [saved.changes, saved.paragraphs, saved.paragraphFormats, saved.notes, saved.noteMoves, saved.bodyMarkers, saved.noteDeletions]
      .some(items => items?.some(change => change.id === id))
      || saved.paragraphs?.some(change => change.kind === DocRevisionKind.Deletion && change.children?.some(child => child.id === id))
    if (!matches) continue
    if (found) throw new RangeError('归档修订身份被多个删除内容区使用。')
    found = owner
  }
  return found
}

export interface DocumentNoteRevisionArchivedBlock extends DocumentNoteRevisionArchiveOwner {
  host: DocumentAuxiliaryBlockHost
  blocks: DocumentBlock[]
  block: DocumentBlock
  target: DocumentRevisionTarget
}

export function documentNoteRevisionArchivedBlock(model: DocumentModel, blockId: string,
  deletions = (model.metadata?.documentRevisions as DocumentRevisionState | undefined)?.noteDeletions ?? []): DocumentNoteRevisionArchivedBlock | undefined {
  let found: DocumentNoteRevisionArchivedBlock | undefined
  for (const owner of documentNoteRevisionArchiveOwners(deletions)) for (const { kind, note } of owner.deletion.archive.notes) {
    const blocks = note.content?.blocks
    if (!blocks) continue
    const block = documentBlockAncestry({ blocks }, blockId)?.at(-1)
    if (!block) continue
    const point = textTargets({ blocks }).find(target => (target.cellBlockId ?? target.blockId) === blockId)
    if (!point || found) throw new RangeError('注释移动的归档原位置没有唯一的文字宿主。')
    const host = { kind: 'note' as const, noteKind: kind, noteId: note.id }
    found = { ...owner, host, blocks, block, target: { ...point, host } }
  }
  return found
}

/** The root's live deletion anchor provides navigation while its actual source
 * paragraphs remain in the archive. It never substitutes for editing offsets. */
export function documentNoteRevisionArchiveNavigation(model: DocumentModel, blockId: string): DocumentNoteDeletionRevision | undefined {
  return documentNoteRevisionArchivedBlock(model, blockId)?.root
}
