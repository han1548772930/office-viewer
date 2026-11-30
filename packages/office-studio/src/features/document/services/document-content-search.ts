import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBlockHostId, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { DOCUMENT_STORY_KEYS } from '../model/document-story'
import { documentDormantNoteDecorationHost, documentDormantNoteDecorations, DOCUMENT_NOTE_DECORATION_HOST_KEYS } from '../model/document-note-decoration-host'
import { runText, runsForTarget, targetKey, type DocumentSelection } from '../model/document-model'
import { documentTextFieldParagraphs, documentTextFieldRangeIntersects, documentTextFieldRanges } from '../model/document-text-fields'
import { assertDocumentPermission, permissionTargetsForChangedBlocks, permissionTargetsForSelection, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { applyDocumentBlockHostModel, documentModelForBlockHost, resolveDocumentBlockHost } from './document-block-host'
import { documentSectionIds } from './section-header-footer'
import { applyDocumentSearchMatchesInScope, createDocumentTextSearcher, documentSearchTextScopes, pointForMatch, type DocumentSearchMatch, type DocumentSearchOptions } from './document-search'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'
import { synchronizeDocumentContentControlsAfterEdit } from './content-control-editing'
import { synchronizeDocumentContentControlBindings, type DocumentContentControlBindingOriginTextEdit } from './content-control-bindings'
import { DocumentTextSearchComputeService } from '../compute/document-text-search-service'
import { assertDocumentTextSearchScope } from '../compute/document-text-matcher'
import type { DocumentTextSearchMetrics } from '../compute/document-text-search-protocol'
import type { WasmTaskBudget } from '../../../platform/wasm/task-protocol'

const defaultSearchCompute = new DocumentTextSearchComputeService()

export type DocumentSearchScope = 'current' | 'body' | 'all'

export interface DocumentContentSearchOptions extends DocumentSearchOptions {
  scope?: DocumentSearchScope
  host?: DocumentAuxiliaryBlockHost
  permissionContext?: DocumentPermissionContext
  maxResults?: number
}

export interface DocumentContentSearchMatch extends DocumentSearchMatch {
  host?: DocumentAuxiliaryBlockHost
  key: string
  matchedText: string
  preview: string
  replaceable: boolean
  reason?: string
}

export interface DocumentContentSearchReplacement {
  model: DocumentModel
  success: number
  failure: number
  changed: boolean
  selection?: DocumentSelection
  host?: DocumentAuxiliaryBlockHost
}

/** A linked header/footer is searched once at its actual stored owner. Empty
 * legacy stories are migrated by the same adapter used for editing. */
export function documentContentSearchHosts(model: DocumentModel): Array<DocumentAuxiliaryBlockHost | undefined> {
  const hosts: Array<DocumentAuxiliaryBlockHost | undefined> = [undefined]
  const seen = new Set<string>()
  for (const sectionId of documentSectionIds(model)) for (const story of DOCUMENT_STORY_KEYS) {
    const host: DocumentAuxiliaryBlockHost = { kind: 'story', sectionId, story }
    const source = resolveDocumentBlockHost(model, host).sourceHost, key = documentBlockHostId(source)
    if (!seen.has(key)) { seen.add(key); hosts.push(source) }
  }
  for (const noteKind of ['footnote', 'endnote'] as const) {
    const notes = noteKind === 'footnote' ? model.footnotes : model.endnotes
    for (const noteId of Object.keys(notes ?? {})) hosts.push({ kind: 'note', noteKind, noteId })
  }
  for (const noteKind of ['footnote', 'endnote'] as const) {
    for (const decoration of DOCUMENT_NOTE_DECORATION_HOST_KEYS) {
      if (model.noteSettings?.[noteKind]?.[decoration]) hosts.push({ kind: 'noteDecoration', noteKind, decoration })
    }
    for (const [index] of documentDormantNoteDecorations(model, noteKind).entries()) hosts.push(documentDormantNoteDecorationHost(model, noteKind, index))
  }
  return hosts
}

export function documentContentSearchMatchKey(match: DocumentSearchMatch, host?: DocumentAuxiliaryBlockHost): string {
  return JSON.stringify([host ? documentBlockHostId(host) : '', targetKey(match.target), match.start, match.end])
}

function replacementStateForHost(model: DocumentModel, permission?: DocumentPermissionContext, linked = false) {
  const paragraphs = new Map(documentTextFieldParagraphs(model).map(paragraph => [paragraph.block.id, paragraph]))
  const fields = documentTextFieldRanges(model)
  return (match: DocumentSearchMatch): { replaceable: boolean; reason?: string } => {
    if (linked) return { replaceable: false, reason: '请先取消“链接到前一节”再编辑此页眉页脚。' }
    const selection = pointForMatch(match)
    try {
      if (permission) {
        const targets = permissionTargetsForSelection(model, selection)
        assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets)
        assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets)
      }
      assertDocumentTextSelectionEditable(model, selection)
      const paragraph = paragraphs.get(match.target.cellBlockId ?? match.target.blockId)
      if (!paragraph) return { replaceable: false, reason: '查找结果的源段落不存在。' }
      const start = paragraph.absoluteStart + match.start, end = paragraph.absoluteStart + match.end
      if (fields.some(field => documentTextFieldRangeIntersects(field, start, end))) {
        return { replaceable: false, reason: '字段显示值需通过所属字段更新。' }
      }
      return { replaceable: true }
    } catch (error) { return { replaceable: false, reason: error instanceof Error ? error.message : String(error) } }
  }
}

function contentSearchRequest(model: DocumentModel, query: string, options: DocumentContentSearchOptions) {
  if (typeof query !== 'string' || query.length > 32768) throw new TypeError('查找文本必须为不超过 32768 个 UTF-16 单位的字符串。')
  const maxResults = options.maxResults ?? 100000
  if (!Number.isSafeInteger(maxResults) || maxResults < 1 || maxResults > 1000000) throw new RangeError('查找结果预算无效。')
  const hosts = options.scope === 'all' && !options.selection ? documentContentSearchHosts(model)
    : [options.scope === 'body' ? undefined : options.host]
  return { hosts, maxResults, search: createDocumentTextSearcher(query, options) }
}

function contentSearchScopes(model: DocumentModel, hosts: Array<DocumentAuxiliaryBlockHost | undefined>, options: DocumentContentSearchOptions) {
  return hosts.map(host => {
    const scoped = host ? documentModelForBlockHost(model, host) : model
    return { host, model: scoped, scopes: documentSearchTextScopes(scoped, options),
      replacementState: replacementStateForHost(scoped, options.permissionContext, host ? resolveDocumentBlockHost(model, host).linked : false) }
  })
}

function contentMatch(scope: ReturnType<typeof contentSearchScopes>[number], match: DocumentSearchMatch, text: string,
  options: DocumentContentSearchOptions): DocumentContentSearchMatch | undefined {
  if (options.permissionContext && !resolveDocumentPermission(scope.model.permissionRules ?? [], options.permissionContext, 'view',
    permissionTargetsForSelection(scope.model, pointForMatch(match))).allowed) return undefined
  return { ...match, ...(scope.host ? { host: cloneModel(scope.host) } : {}), key: documentContentSearchMatchKey(match, scope.host),
    matchedText: text.slice(match.start, match.end), preview: text.slice(Math.max(0, match.start - 36), Math.min(text.length, match.end + 64)),
    ...scope.replacementState(match) }
}

export function findDocumentContentMatches(model: DocumentModel, query: string, options: DocumentContentSearchOptions = {}): DocumentContentSearchMatch[] {
  const request = contentSearchRequest(model, query, options)
  if (!query) return []
  const result: DocumentContentSearchMatch[] = []
  for (const scope of contentSearchScopes(model, request.hosts, options)) for (const target of scope.scopes) {
    for (const range of request.search(target.text, target.from, target.to)) {
      const match = contentMatch(scope, { target: target.target, ...range }, target.text, options)
      if (!match) continue
      if (result.length === request.maxResults) throw new RangeError('查找结果超过本次预算，请缩小范围或增加结果预算。')
      result.push(match)
    }
  }
  return result
}

export interface DocumentContentSearchTaskOptions extends DocumentContentSearchOptions {
  signal?: AbortSignal
  deadline?: number
  assertCurrent?: () => void
  onProgress?: (progress: { processedTargets: number; totalTargets: number; scannedTextUnits: number }) => void
  execution?: 'auto' | 'worker' | 'cooperative'
  computeService?: DocumentTextSearchComputeService
  revision?: number
  budget?: Partial<WasmTaskBudget>
  onMetrics?: (metrics: DocumentTextSearchMetrics) => void
}

/** Cooperative fallback uses the identical matcher and permissions. Cancellation
 * discards the unpublished result; no partial search state becomes authoritative. */
export async function findDocumentContentMatchesAsync(model: DocumentModel, query: string,
  options: DocumentContentSearchTaskOptions = {}): Promise<DocumentContentSearchMatch[]> {
  const deadline = options.deadline ?? Date.now() + 60_000
  if (!Number.isFinite(deadline) || deadline < 0) throw new RangeError('查找任务截止时间无效。')
  const assertCurrent = () => {
    if (options.signal?.aborted) throw options.signal.reason ?? new DOMException('查找已取消。', 'AbortError')
    if (Date.now() > deadline) throw new RangeError('查找任务已超过截止时间，请缩小范围或增加任务时间。')
    options.assertCurrent?.()
  }
  assertCurrent()
  const request = contentSearchRequest(model, query, options)
  if (!query) return []
  const scopes = contentSearchScopes(model, request.hosts, options), result: DocumentContentSearchMatch[] = []
  const totalTargets = scopes.reduce((sum, scope) => sum + scope.scopes.length, 0)
  let processedTargets = 0, scannedTextUnits = 0, checked = 0, turnStart = Date.now()
  const progress = () => { options.onProgress?.({ processedTargets, totalTargets, scannedTextUnits }); assertCurrent() }
  const yieldTask = async () => { progress(); await new Promise<void>(resolve => globalThis.setTimeout(resolve, 0)); assertCurrent(); turnStart = Date.now() }
  progress()
  const worker = options.execution === 'worker' || options.execution !== 'cooperative' && (typeof Worker !== 'undefined' || !!options.computeService)
  if (worker && totalTargets) {
    const targets = scopes.flatMap(scope => scope.scopes.map(target => ({ scope, target })))
    const possibleMatches = targets.reduce((sum, entry) => sum + Math.floor((entry.target.to - entry.target.from) / Math.max(1, query.length)), 0)
    const rawBudget = Math.min(1000000, Math.floor((options.budget?.maxOutputBytes ?? 16 * 1024 * 1024) / 12), Math.max(1, possibleMatches))
    const task = await (options.computeService ?? defaultSearchCompute).run(targets.map(entry => entry.target), query, {
      unitId: model.id ?? 'standalone', revision: options.revision, caseSensitive: options.caseSensitive,
      wholeWord: options.wholeWord, locale: options.locale, maxResults: rawBudget, budget: options.budget,
      deadline, signal: options.signal, assertCurrent, onProgress: options.onProgress,
    })
    assertCurrent(); turnStart = Date.now()
    for (let index = 0; index < task.ranges.length; index += 3) {
      const [targetIndex, start, end] = task.ranges.subarray(index, index + 3), entry = targets[targetIndex]!
      const match = contentMatch(entry.scope, { target: entry.target.target, start, end }, entry.target.text, options)
      if (match) {
        if (result.length === request.maxResults) throw new RangeError('查找结果超过本次预算，请缩小范围或增加结果预算。')
        result.push(match)
      }
      if (index % 384 === 0 && Date.now() - turnStart >= 8) {
        await new Promise<void>(resolve => globalThis.setTimeout(resolve, 0)); assertCurrent(); turnStart = Date.now()
      }
    }
    assertCurrent(); options.onMetrics?.(task.metrics); assertCurrent()
    return result
  }
  for (const scope of scopes) for (const target of scope.scopes) {
    assertCurrent()
    for (const range of request.search(target.text, target.from, target.to)) {
      const match = contentMatch(scope, { target: target.target, ...range }, target.text, options)
      if (match) {
        if (result.length === request.maxResults) throw new RangeError('查找结果超过本次预算，请缩小范围或增加结果预算。')
        result.push(match)
      }
      if (++checked % 128 === 0 && Date.now() - turnStart >= 8) await yieldTask()
    }
    processedTargets++; scannedTextUnits += target.to - target.from
    if (Date.now() - turnStart >= 8) await yieldTask()
  }
  progress(); assertCurrent()
  return result
}

/** Verify all captured ranges against the original source before changing any
 * host. Duplicate/overlapping/stale ranges never publish partial content. */
export function prepareDocumentContentSearchReplacement(model: DocumentModel, matches: readonly DocumentContentSearchMatch[], replacement: string,
  permissionContext?: DocumentPermissionContext): DocumentContentSearchReplacement {
  if (typeof replacement !== 'string') throw new TypeError('替换文本必须为字符串。')
  const scopes = new Map<string, {
    host?: DocumentAuxiliaryBlockHost
    model: DocumentModel
    replacementState: ReturnType<typeof replacementStateForHost>
    matches: DocumentContentSearchMatch[]
    targets: Map<string, { text: string; matches: DocumentContentSearchMatch[] }>
  }>()
  const groups: Array<{ host?: DocumentAuxiliaryBlockHost; matches: DocumentContentSearchMatch[] }> = []
  const seen = new Set<string>()
  const normalizedReplacement = replacement.replace(/\r\n?/g, '\n')
  let success = 0, failure = 0
  for (const match of matches) {
    const key = documentContentSearchMatchKey(match, match.host)
    if (seen.has(key) || key !== match.key) throw new RangeError('查找结果重复或身份已变化。')
    seen.add(key)
    const hostKey = match.host ? documentBlockHostId(match.host) : ''
    let scope = scopes.get(hostKey)
    if (!scope) {
      const scoped = match.host ? documentModelForBlockHost(model, match.host) : model
      scope = { host: match.host ? cloneModel(match.host) : undefined, model: scoped,
        replacementState: replacementStateForHost(scoped, permissionContext, match.host ? resolveDocumentBlockHost(model, match.host).linked : false),
        matches: [], targets: new Map() }
      scopes.set(hostKey, scope)
    }
    const targetId = targetKey(match.target)
    let target = scope.targets.get(targetId)
    if (!target) {
      target = { text: runText(runsForTarget(scope.model, match.target)), matches: [] }
      scope.targets.set(targetId, target)
    }
    assertDocumentTextSearchScope(target.text, match.start, match.end)
    if (match.end === match.start || target.text.slice(match.start, match.end) !== match.matchedText) throw new RangeError('查找结果已过期，请重新查找。')
    if (!scope.replacementState(match).replaceable) { failure++; continue }
    if (!scope.matches.length) groups.push(scope)
    target.matches.push(match)
    scope.matches.push(match)
    success++
  }
  for (const scope of scopes.values()) for (const target of scope.targets.values()) {
    target.matches.sort((left, right) => left.start - right.start)
    let previousEnd = 0
    for (const match of target.matches) {
      if (match.start < previousEnd) throw new RangeError('替换范围不能重叠。')
      previousEnd = match.end
    }
  }
  const candidate = cloneModel(model)
  if (!success) return { model: candidate, success: 0, failure, changed: false }
  const changedGroups = groups.map(({ host, matches }) => ({ host, matches: matches.filter(match => match.matchedText !== normalizedReplacement) }))
    .filter(group => group.matches.length)
  if (!changedGroups.length) return { model: candidate, success, failure, changed: false }
  const origins: Array<{ host?: DocumentAuxiliaryBlockHost; edits: DocumentContentControlBindingOriginTextEdit[] }> = []
  let selection: DocumentSelection | undefined, selectedHost: DocumentAuxiliaryBlockHost | undefined
  // The resulting caret belongs to the first result in deterministic source order.
  for (const group of [...changedGroups].reverse()) {
    const scoped = group.host ? documentModelForBlockHost(candidate, group.host, true) : candidate
    const result = applyDocumentSearchMatchesInScope(scoped, group.matches, replacement, permissionContext)
    if (group.host) applyDocumentBlockHostModel(candidate, group.host, scoped)
    origins.push({ ...(group.host ? { host: group.host } : {}), edits: result.originTextEdits })
    selection = result.selection; selectedHost = group.host
  }
  const editResult = synchronizeDocumentContentControlsAfterEdit(model, candidate, { origin: 'text-input' })
  const bindings = synchronizeDocumentContentControlBindings(model, candidate, { selection, host: selectedHost,
    originTextEditsByHost: origins, editResult, permissionContext })
  if (permissionContext) assertDocumentPermission(model.permissionRules ?? [], permissionContext, 'edit', permissionTargetsForChangedBlocks(model, candidate))
  return { model: candidate, success, failure, changed: true,
    selection: bindings.selection ?? selection, ...(selectedHost ? { host: selectedHost } : {}) }
}
