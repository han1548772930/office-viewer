import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { assertDocumentBookmarkName, assertDocumentBookmarkParagraphRange, documentBookmarkMetadata, documentBookmarkNameKey,
  setDocumentBookmarks, type DocumentBookmark, type DocumentBookmarkEndpoint } from '../model/document-bookmark-anchors'
import { documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentId, orderedSelection, runText, runsForTarget, sameTarget, textTargets, type DocumentSelection } from '../model/document-model'
import { documentTableSelectedTextTargets } from '../model/document-table-selection'
import { documentTextFieldParagraphs } from '../model/document-text-fields'
import { assertDocumentNoteReferenceBoundaryRank } from '../model/document-note-boundary'
import { assertDocumentPermission, permissionTargetsForChangedBlocks, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentModelForBlockHost, documentModelForStoredBlockHost, resolveDocumentBlockHost } from './document-block-host'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'
import { remapDocumentBookmarkReferences, type DocumentBookmarkReferenceEditRange } from './document-bookmark-references'

export interface DocumentBookmarkRangeRequest {
  range: DocumentSelection
  /** A target address. Bookmark commands themselves always own the full model. */
  rangeHost?: DocumentAuxiliaryBlockHost | null
  startNoteReferenceCount?: number
  endNoteReferenceCount?: number
}
export type DocumentBookmarkCommand =
  | ({ id: 'doc.command.add-bookmark'; name: string; bookmarkId?: string; replaceExisting?: boolean; hidden?: boolean } & DocumentBookmarkRangeRequest)
  | ({ id: 'doc.command.update-bookmark'; bookmarkId: string; name?: string; hidden?: boolean } & Partial<DocumentBookmarkRangeRequest>)
  | { id: 'doc.command.remove-bookmark'; bookmarkId: string }

export interface DocumentBookmarkLocation {
  bookmark: DocumentBookmark
  selection: DocumentSelection
  model: DocumentModel
  host?: DocumentAuxiliaryBlockHost
  stored?: true
  startNoteReferenceCount: number
  endNoteReferenceCount: number
}
export interface DocumentBookmarkCapability { available: boolean; reason?: string }

export function isDocumentBookmarkCommand(command: { id: string }): command is DocumentBookmarkCommand {
  return ['doc.command.add-bookmark', 'doc.command.update-bookmark', 'doc.command.remove-bookmark'].includes(command.id)
}

function textSelection(model: DocumentModel, selection: DocumentSelection): DocumentSelection {
  if (!selection || typeof selection !== 'object' || !selection.anchor || !selection.focus) throw new TypeError('书签需要真实文字选区。')
  if (selection.tableSelection) {
    const selected = documentTableSelectedTextTargets(model, selection.tableSelection), all = textTargets(model)
    selected.sort((a, b) => all.findIndex(target => sameTarget(target, a)) - all.findIndex(target => sameTarget(target, b)))
    const first = selected[0], last = selected.at(-1)
    if (!first || !last) throw new RangeError('书签选中的表格没有文字段落。')
    selection = { anchor: { ...first, offset: 0 }, focus: { ...last, offset: runText(runsForTarget(model, last)).length } }
  }
  const targets = textTargets(model)
  for (const point of [selection.anchor, selection.focus]) {
    if (!targets.some(target => sameTarget(target, point))) throw new RangeError('书签选区指向的文字已不存在。')
  }
  const range = orderedSelection(model, selection)
  return { anchor: { ...range.start }, focus: { ...range.end } }
}

function resolvedRange(model: DocumentModel, request: DocumentBookmarkRangeRequest, forEdit: boolean) {
  const host = request.rangeHost ?? undefined
  const view = host ? resolveDocumentBlockHost(model, host) : undefined
  const scoped = host ? documentModelForBlockHost(model, host, forEdit) : model
  const selection = textSelection(scoped, request.range), paragraphs = documentTextFieldParagraphs(scoped)
  const endpoint = (point: DocumentSelection['anchor'], suppliedRank?: number): DocumentBookmarkEndpoint => {
    const blockId = point.cellBlockId ?? point.blockId, paragraph = paragraphs.find(item => item.block.id === blockId)
    if (!paragraph) throw new RangeError('书签端点没有真实文字段落。')
    const rank = assertDocumentNoteReferenceBoundaryRank(paragraph.noteReferences, point.offset, suppliedRank)
    return { blockId, offset: point.offset, ...(suppliedRank === undefined ? {} : { noteReferenceCount: rank }) }
  }
  const start = endpoint(selection.anchor, request.startNoteReferenceCount), end = endpoint(selection.focus, request.endNoteReferenceCount)
  assertDocumentBookmarkParagraphRange({ id: 'range', name: 'range', start, end }, paragraphs)
  return { scoped, selection, start, end, host: view?.sourceHost }
}

function permission(model: DocumentModel, scoped: DocumentModel, selection: DocumentSelection, context: DocumentPermissionContext, edit: boolean): void {
  const targets = permissionTargetsForSelection(scoped, selection)
  if (!targets.length) throw new RangeError('书签选区没有有效权限目标。')
  assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets)
  if (edit) {
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', targets)
    assertDocumentTextSelectionEditable(scoped, selection)
  }
}

function assertReferenceEditsEditable(model: DocumentModel, host: DocumentAuxiliaryBlockHost | undefined,
  edits: readonly DocumentBookmarkReferenceEditRange[], context: DocumentPermissionContext): void {
  if (!edits.length) return
  const scoped = host ? documentModelForStoredBlockHost(model, host) : model, targets = textTargets(scoped)
  for (const edit of edits) {
    const start = targets.find(target => (target.cellBlockId ?? target.blockId) === edit.blockId)
    const end = targets.find(target => (target.cellBlockId ?? target.blockId) === (edit.endBlockId ?? edit.blockId))
    if (!start || !end) throw new RangeError('书签引用的文字宿主已不存在。')
    permission(model, scoped, { anchor: { ...start, offset: edit.startOffset }, focus: { ...end, offset: edit.endOffset } }, context, true)
  }
}

/** Exact public IDs/aliases retain upstream ordering. Case folding is only the
 * authored Word-name fallback, so ambiguous imported aliases are not guessed. */
export function documentBookmarkByNameOrId(model: Pick<DocumentModel, 'metadata'>, idOrName: string): DocumentBookmark | undefined {
  if (typeof idOrName !== 'string' || !idOrName) return undefined
  const bookmarks = documentBookmarkMetadata(model.metadata)
  return bookmarks.find(bookmark => bookmark.id === idOrName) ?? bookmarks.find(bookmark => bookmark.name === idOrName)
    ?? bookmarks.find(bookmark => bookmark.metadata?.nameContract !== 'univer' && documentBookmarkNameKey(bookmark.name) === documentBookmarkNameKey(idOrName))
}

export function documentBookmarkLocation(model: DocumentModel, idOrName: string,
  context: DocumentPermissionContext = { documentId: model.id ?? '', userId: 'local-user' }, edit = false): DocumentBookmarkLocation | undefined {
  const bookmark = documentBookmarkByNameOrId(model, idOrName)
  if (!bookmark) return undefined
  const scoped = bookmark.host ? documentModelForStoredBlockHost(model, bookmark.host) : model
  const paragraphs = documentTextFieldParagraphs(scoped), targets = textTargets(scoped)
  assertDocumentBookmarkParagraphRange(bookmark, paragraphs)
  const point = (endpoint: DocumentBookmarkEndpoint) => {
    const target = targets.find(item => (item.cellBlockId ?? item.blockId) === endpoint.blockId)
    if (!target) throw new RangeError('书签的文字段落已不存在。')
    return { ...target, offset: endpoint.offset }
  }
  const selection = { anchor: point(bookmark.start), focus: point(bookmark.end) }
  permission(model, scoped, selection, context, edit)
  const rank = (endpoint: DocumentBookmarkEndpoint) => assertDocumentNoteReferenceBoundaryRank(paragraphs.find(item => item.block.id === endpoint.blockId)!.noteReferences,
    endpoint.offset, endpoint.noteReferenceCount)
  const stored = bookmark.host?.kind === DocHostKind.Story && !sameDocumentBlockHost(resolveDocumentBlockHost(model, bookmark.host).sourceHost, bookmark.host)
  return { bookmark: cloneModel(bookmark), model: scoped, selection, host: bookmark.host ? cloneModel(bookmark.host) : undefined, ...(stored ? { stored: true as const } : {}),
    startNoteReferenceCount: rank(bookmark.start), endNoteReferenceCount: rank(bookmark.end) }
}

export function documentBookmarkSelectionCapability(model: DocumentModel, request: DocumentBookmarkRangeRequest,
  context: DocumentPermissionContext): DocumentBookmarkCapability {
  try {
    const result = resolvedRange(model, request, true)
    permission(model, result.scoped, result.selection, context, true)
    return { available: true }
  } catch (error) { return { available: false, reason: error instanceof Error ? error.message : String(error) } }
}

export function documentBookmarkMutationCapability(model: DocumentModel, id: string, context: DocumentPermissionContext): DocumentBookmarkCapability {
  try {
    if (!documentBookmarkLocation(model, id, context, true)) throw new RangeError('书签已不存在。')
    return { available: true }
  } catch (error) { return { available: false, reason: error instanceof Error ? error.message : String(error) } }
}

export function visibleDocumentBookmarks(model: DocumentModel, context: DocumentPermissionContext, includeHidden = false): DocumentBookmark[] {
  return documentBookmarkMetadata(model.metadata).flatMap(bookmark => {
    if (!includeHidden && bookmark.name.startsWith('_')) return []
    try { return documentBookmarkLocation(model, bookmark.id, context) ? [cloneModel(bookmark)] : [] } catch { return [] }
  })
}

/** Metadata changes are prepared and authorized in one detached candidate.
 * The application bus owns undo/redo and preserves the caller's input owner. */
export function executeDocumentBookmarkCommand(model: DocumentModel, selection: DocumentSelection, command: DocumentBookmarkCommand,
  context: DocumentPermissionContext): DocumentSelection {
  if (documentEditingBlockHost(model)) throw new RangeError('书签命令需要完整文档模型。')
  const bookmarks = documentBookmarkMetadata(model.metadata), candidate = cloneModel(model)
  const identity = (value: unknown) => typeof value === 'string' && !!value && value.length <= 256 && value.trim() === value
  const find = (id: unknown) => {
    if (!identity(id)) throw new TypeError('书签标识无效。')
    const existing = bookmarks.find(bookmark => bookmark.id === id)
    if (!existing) throw new RangeError('书签已不存在。')
    documentBookmarkLocation(model, existing.id, context, true)
    return existing
  }
  if (command.id === 'doc.command.remove-bookmark') {
    const existing = find(command.bookmarkId)
    setDocumentBookmarks(candidate, bookmarks.filter(bookmark => bookmark.id !== existing.id))
  } else {
    if (command.id === 'doc.command.add-bookmark') {
      assertDocumentBookmarkName(command.name, command.hidden === true)
      if (command.replaceExisting !== undefined && typeof command.replaceExisting !== 'boolean') throw new TypeError('替换书签选项无效。')
    }
    const existing = command.id === 'doc.command.update-bookmark' ? find(command.bookmarkId)
      : command.replaceExisting ? bookmarks.find(bookmark => documentBookmarkNameKey(bookmark.name) === documentBookmarkNameKey(command.name)) : undefined
    if (existing && command.id === 'doc.command.add-bookmark') documentBookmarkLocation(model, existing.id, context, true)
    const name = command.name ?? existing?.name
    if (name === undefined) throw new TypeError('书签名称不能为空。')
    if (!existing || name !== existing.name) assertDocumentBookmarkName(name, command.hidden === true)
    if (command.hidden !== undefined && (typeof command.hidden !== 'boolean' || command.hidden !== name.startsWith('_'))) throw new TypeError('隐藏书签状态与名称不一致。')
    if ((!existing || name !== existing.name) && bookmarks.some(bookmark => bookmark.id !== existing?.id
      && documentBookmarkNameKey(bookmark.name) === documentBookmarkNameKey(name))) throw new TypeError('书签名称已存在。')
    if (command.id === 'doc.command.update-bookmark' && command.range === undefined
      && (command.rangeHost !== undefined || command.startNoteReferenceCount !== undefined || command.endNoteReferenceCount !== undefined)) throw new TypeError('移动书签需要同时提供完整选区。')
    const range = command.range ? resolvedRange(model, command as DocumentBookmarkRangeRequest, true) : undefined
    if (range) permission(model, range.scoped, range.selection, context, true)
    if (!existing && !range) throw new TypeError('新增书签需要真实文字选区。')
    const id = existing?.id ?? (command.id === 'doc.command.add-bookmark' ? command.bookmarkId ?? documentId('bookmark') : command.bookmarkId)
    if (!identity(id) || bookmarks.some(bookmark => bookmark.id === id && bookmark.id !== existing?.id)) throw new TypeError('书签标识重复或无效。')
    if (existing && command.id === 'doc.command.add-bookmark' && command.bookmarkId !== undefined && command.bookmarkId !== existing.id) throw new TypeError('替换书签不能改变已有标识。')
    const bookmark: DocumentBookmark = { ...(existing ? cloneModel(existing) : {}), id, name,
      start: range?.start ?? cloneModel(existing!.start), end: range?.end ?? cloneModel(existing!.end),
      host: range ? range.host : existing?.host, hidden: name.startsWith('_') }
    const source = bookmark.metadata?.univerBodyBookmarkSource
    if (source && typeof source === 'object' && !Array.isArray(source)) bookmark.metadata = { ...bookmark.metadata,
      univerBodyBookmarkSource: { ...source, rangeId: id, properties: { ...Reflect.get(source, 'properties'), bookmarkId: name } } }
    if (existing && name !== existing.name) {
      const remap = (value: string) => value !== existing.id && documentBookmarkByNameOrId(model, value)?.id === existing.id ? name : undefined
      assertReferenceEditsEditable(model, undefined, remapDocumentBookmarkReferences(candidate.blocks, remap), context)
      for (const entry of documentStoredBlockHosts(candidate)) {
        assertReferenceEditsEditable(model, entry.host, remapDocumentBookmarkReferences(entry.blocks, remap), context)
      }
    }
    setDocumentBookmarks(candidate, existing ? bookmarks.map(item => item.id === existing.id ? bookmark : item) : [...bookmarks, bookmark])
  }
  const changedTargets = permissionTargetsForChangedBlocks(model, candidate)
  if (changedTargets.length) {
    assertDocumentPermission(model.permissionRules ?? [], context, 'view', changedTargets)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', changedTargets)
  }
  Object.assign(model, candidate)
  return selection
}
