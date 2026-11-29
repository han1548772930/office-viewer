import type { OfficeStudio } from './office-studio'
import type { DocumentModel } from '../domain/model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { sameTarget, type DocumentSelection } from '../features/document/model/document-model'
import { validateDocumentBlockHost } from '../features/document/services/document-block-host'
import { findDocumentContentMatches, prepareDocumentContentSearchReplacement, type DocumentContentSearchMatch,
  type DocumentContentSearchReplacement, type DocumentSearchScope } from '../features/document/services/document-content-search'
import type { DocumentPermissionContext } from '../features/document/permissions/document-permissions'
import { documentSelectionAtPublicBodyRange } from './document-public-body'
import { resolveDocumentSegmentHost } from './document-segments'

export const DOCUMENT_SEARCH_REPLACE_COMMAND = 'docs.command.replace'

/** Fixed upstream query names. Scope/host/selection extend the local command without
 * changing the meaning of the public body range or whole-word option. */
export interface DocumentSearchQuery {
  findString: string
  caseSensitive?: boolean
  matchesTheWholeWord?: boolean
  replaceRevealed?: boolean
  findBy?: string | number
  findDirection?: string | number
  findScope?: string | number
  matchesTheWholeCell?: boolean
}

export interface DocumentSearchReplaceRequest {
  unitId: string
  query: DocumentSearchQuery
  replaceString: string
  range?: { startOffset: number; endOffset: number; segmentId?: string }
  scope?: DocumentSearchScope
  host?: DocumentAuxiliaryBlockHost
  selection?: DocumentSelection
  /** Captured search results keep their original UTF-16 ranges and matched text. */
  matches?: readonly DocumentContentSearchMatch[]
  locale?: string
  maxResults?: number
  expectedRevision?: number
  expectedHistoryGeneration?: number
  inputGeneration?: number
}

export interface DocumentSearchReplaceResult {
  success: number
  failure: number
  changed: boolean
  selectionCurrent: boolean
  selection?: DocumentSelection
  host?: DocumentAuxiliaryBlockHost
  modelRevision?: number
  inputGeneration?: number
}

export function assertDocumentSearchReplaceRequest(value: unknown): asserts value is DocumentSearchReplaceRequest {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('查找替换参数必须为对象。')
  const request = value as DocumentSearchReplaceRequest
  if (typeof request.unitId !== 'string' || !request.unitId.trim() || !request.query || typeof request.query !== 'object'
    || Array.isArray(request.query) || typeof request.query.findString !== 'string' || request.query.findString.length > 32768
    || typeof request.replaceString !== 'string' || request.replaceString.length > 16_777_216
    || request.query.caseSensitive !== undefined && typeof request.query.caseSensitive !== 'boolean'
    || request.query.matchesTheWholeWord !== undefined && typeof request.query.matchesTheWholeWord !== 'boolean'
    || request.scope !== undefined && !['current', 'body', 'all'].includes(request.scope)
    || request.locale !== undefined && typeof request.locale !== 'string'
    || request.matches !== undefined && (!Array.isArray(request.matches) || request.matches.length > 1_000_000)) {
    throw new TypeError('查找替换的文档、文字、范围或选项无效。')
  }
  if (request.host) validateDocumentBlockHost(request.host)
  for (const name of ['expectedRevision', 'expectedHistoryGeneration', 'inputGeneration', 'maxResults'] as const) {
    const number = request[name]
    if (number !== undefined && (!Number.isSafeInteger(number) || number < (name === 'expectedRevision' ? 0 : 1)
      || name === 'maxResults' && number > 1_000_000)) throw new TypeError('查找替换的版本或预算无效。')
  }
  if (request.range) {
    const range = request.range
    if (!Number.isSafeInteger(range.startOffset) || !Number.isSafeInteger(range.endOffset) || range.startOffset < 0
      || range.endOffset <= range.startOffset || range.segmentId !== undefined && typeof range.segmentId !== 'string'
      || request.matches !== undefined || request.selection !== undefined) throw new TypeError('替换的公开文字范围无效。')
  }
}

/** Prepare after BeforeCommandExecute has been checked. Captured results are
 * compared with a fresh query so a changed search option cannot author old hits. */
export function prepareDocumentSearchReplaceRequest(model: DocumentModel, request: DocumentSearchReplaceRequest,
  permission: DocumentPermissionContext): DocumentContentSearchReplacement {
  assertDocumentSearchReplaceRequest(request)
  let host = request.host
  if (request.range?.segmentId !== undefined) {
    const segmentHost = resolveDocumentSegmentHost(model, request.range.segmentId)
    if (host && !sameDocumentBlockHost(host, segmentHost)) throw new RangeError('公开片段与替换内容区不一致。')
    host = segmentHost
  }
  const options = { scope: request.range ? 'current' as const : request.scope, host, selection: request.selection,
    caseSensitive: request.query.caseSensitive, wholeWord: request.query.matchesTheWholeWord,
    locale: request.locale, maxResults: request.maxResults, permissionContext: permission }
  const currentMatches = findDocumentContentMatches(model, request.query.findString, options)
  let matches = currentMatches
  if (request.range) {
    const selection = documentSelectionAtPublicBodyRange(model, request.range.startOffset, request.range.endOffset, host)
    matches = selection ? currentMatches.filter(match => sameDocumentBlockHost(match.host, host)
      && sameTarget(match.target, selection.anchor) && sameTarget(match.target, selection.focus)
      && match.start === selection.anchor.offset && match.end === selection.focus.offset) : []
    if (!matches.length) return { model, success: 0, failure: 1, changed: false }
  } else if (request.matches) {
    const available = new Map(currentMatches.map(match => [match.key, match]))
    for (const match of request.matches) {
      const current = available.get(match.key)
      if (!current || current.matchedText !== match.matchedText) throw new RangeError('查找结果或选项已经改变，请重新查找。')
    }
    matches = [...request.matches]
  }
  return prepareDocumentContentSearchReplacement(model, matches, request.replaceString, permission)
}

/** The studio supplies its content-history transaction and host-aware input
 * publication, keeping private history state out of the search feature. */
export function registerDocumentSearchCommands(api: OfficeStudio,
  commit: (request: DocumentSearchReplaceRequest, plan: DocumentContentSearchReplacement) => DocumentSearchReplaceResult): void {
  api.registerCommand<unknown, DocumentSearchReplaceResult>(DOCUMENT_SEARCH_REPLACE_COMMAND, raw => {
    if (raw === undefined) return { success: 0, failure: 0, changed: false, selectionCurrent: false }
    assertDocumentSearchReplaceRequest(raw)
    const current = api.getDocumentModel(raw.unitId)
    if (!current) return { success: 0, failure: raw.range ? 1 : raw.matches?.length ?? 0, changed: false, selectionCurrent: false }
    const revision = api.getDocumentRevision(raw.unitId), generation = api.editor.history.captureSavepoint(raw.unitId).generation
    if (raw.expectedRevision !== undefined && raw.expectedRevision !== revision
      || raw.expectedHistoryGeneration !== undefined && raw.expectedHistoryGeneration !== generation
      || Object.hasOwn(raw, 'inputGeneration') && raw.inputGeneration !== api.getDocumentInputState(raw.unitId)?.generation) {
      throw new RangeError('文档内容、历史或输入目标已更改，请重新执行替换。')
    }
    const permission = { documentId: raw.unitId, userId: api.currentUserId, permissionAdminUserId: api.permissionAdminUserId }
    const plan = prepareDocumentSearchReplaceRequest(current, raw, permission)
    if (api.isDisposed || api.getDocumentModel(raw.unitId) !== current || api.getDocumentRevision(raw.unitId) !== revision
      || api.editor.history.captureSavepoint(raw.unitId).generation !== generation) throw new RangeError('准备替换期间文档已更改。')
    return commit(raw, plan)
  })
}
