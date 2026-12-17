import { DocInputKind } from '../domain/document-kinds'
import type { FDocument } from './facade'
import { cloneModel } from '../domain/serialization'
import { documentBookmarkLocation, documentBookmarkByNameOrId, visibleDocumentBookmarks, type DocumentBookmarkCommand,
  type DocumentBookmarkRangeRequest } from '../features/document/services/document-bookmarks'
import type { DocumentBookmark } from '../features/document/model/document-bookmark-anchors'
import { sameDocumentBlockHost } from '../features/document/model/document-block-host'
import { cloneDocumentSelection } from '../features/document/model/document-table-selection'
import { collapsedSelection, documentId, textTargets, type DocumentSelection } from '../features/document/model/document-model'

export interface DocumentBookmarkReadOptions { includeHidden?: boolean; segmentId?: string }
export interface DocumentBookmarkCreateOptions extends Partial<DocumentBookmarkRangeRequest> {
  bookmarkId?: string; replaceExisting?: boolean; hidden?: boolean
}
export interface DocumentBookmarkUpdateOptions extends Partial<DocumentBookmarkRangeRequest> { name?: string; hidden?: boolean }

const context = (owner: FDocument) => ({ documentId: owner.id, userId: owner.getCurrentUserId() })
const optionsRecord = (options: unknown) => {
  if (!options || typeof options !== 'object' || Array.isArray(options)) throw new TypeError('书签选项必须为对象。')
}

function commandSelection(owner: FDocument): DocumentSelection {
  const input = owner.getInputState()
  if (input?.valid && input.location.kind === DocInputKind.Body) return cloneDocumentSelection(input.location.selection)
  const target = textTargets(owner.getModel())[0]
  if (!target) throw new RangeError('文档没有可定位的书签操作选区。')
  return collapsedSelection({ ...target, offset: 0 })
}

export function getDocumentBookmarks(owner: FDocument, options: DocumentBookmarkReadOptions = {}): DocumentBookmark[] {
  optionsRecord(options)
  if (options.includeHidden !== undefined && typeof options.includeHidden !== 'boolean'
    || options.segmentId !== undefined && typeof options.segmentId !== 'string') throw new TypeError('书签读取选项无效。')
  const host = options.segmentId === undefined ? undefined : owner.getSegmentHost(options.segmentId)
  return visibleDocumentBookmarks(owner.getModel(), context(owner), options.includeHidden)
    .filter(bookmark => options.segmentId === undefined || sameDocumentBlockHost(bookmark.host, host))
}

export function getDocumentBookmark(owner: FDocument, idOrName: string): DocumentBookmark | null {
  try { return documentBookmarkLocation(owner.getModel(), idOrName, context(owner))?.bookmark ?? null } catch { return null }
}

export function addDocumentBookmark(owner: FDocument, name: string, options: DocumentBookmarkCreateOptions = {}): DocumentBookmark | null {
  optionsRecord(options)
  const input = owner.getInputState(), sourceSelection = commandSelection(owner)
  const range = options.range ?? (input?.valid && input.location.kind === DocInputKind.Body ? cloneDocumentSelection(input.location.selection) : sourceSelection)
  const rangeHost = Object.hasOwn(options, 'rangeHost') ? options.rangeHost
    : options.range === undefined && input?.valid && input.location.kind === DocInputKind.Body ? input.location.host : undefined
  const existing = options.replaceExisting ? documentBookmarkByNameOrId(owner.getModel(), name) : undefined
  const id = options.bookmarkId ?? existing?.id ?? documentId('bookmark')
  const command: DocumentBookmarkCommand = { id: 'doc.command.add-bookmark', name, ...cloneModel(options), bookmarkId: id, range: cloneDocumentSelection(range), rangeHost }
  const result = owner.executeCommand(command, sourceSelection)
  return result.changed || existing ? getDocumentBookmark(owner, id) : null
}

export function updateDocumentBookmark(owner: FDocument, idOrName: string, options: DocumentBookmarkUpdateOptions): boolean {
  optionsRecord(options)
  const bookmark = documentBookmarkByNameOrId(owner.getModel(), idOrName)
  if (!bookmark) return false
  return owner.executeCommand({ id: 'doc.command.update-bookmark', ...cloneModel(options), bookmarkId: bookmark.id }, commandSelection(owner)).changed
}

export function removeDocumentBookmark(owner: FDocument, idOrName: string): boolean {
  const bookmark = documentBookmarkByNameOrId(owner.getModel(), idOrName)
  return !!bookmark && owner.executeCommand({ id: 'doc.command.remove-bookmark', bookmarkId: bookmark.id }, commandSelection(owner)).changed
}

export function goToDocumentBookmark(owner: FDocument, idOrName: string, select = false): boolean {
  if (typeof select !== 'boolean') throw new TypeError('书签导航选择选项无效。')
  const source = owner.getModel(), revision = owner.getModelRevision(), history = owner.getHistoryGeneration(), userId = owner.getCurrentUserId()
  const location = documentBookmarkLocation(source, idOrName, context(owner))
  if (!location) return false
  const selection = select ? location.selection : collapsedSelection(location.selection.anchor)
  owner.setInputSelection(selection, undefined, location.host, location.stored === true)
  const input = owner.getInputState()
  return source === owner.getModel() && revision === owner.getModelRevision() && history === owner.getHistoryGeneration() && userId === owner.getCurrentUserId()
    && input?.valid === true && input.location.kind === DocInputKind.Body && input.location.stored === location.stored && sameDocumentBlockHost(input.location.host, location.host)
    && JSON.stringify(input.location.selection) === JSON.stringify(selection)
}
