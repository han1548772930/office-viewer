import type { DocumentModel } from '../../../domain/model'
import { executeDocumentCommand } from '../commands/document-commands.ts'
import type { DocumentPermissionContext } from '../permissions/document-permissions'
import { assertNativeDocumentProtectionAllows } from '../model/document-review-protection'
import { orderedSelection, runText, runsForTarget, sameTarget, targetKey, textTargets, type DocumentPoint, type DocumentSelection, type TextTarget } from '../model/document-model.ts'
import { documentTableSelectedTextTargets } from '../model/document-table-selection'
import { cloneModel } from '../../../domain/serialization'
import { resolveDocumentContentControlTextInputId, synchronizeDocumentContentControlsAfterEdit } from './content-control-editing'
import { synchronizeDocumentContentControlBindings, type DocumentContentControlBindingOriginTextEdit } from './content-control-bindings'
import { documentEditingBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from './document-block-host'
import { assertDocumentPermission, permissionTargetsForChangedBlocks, permissionTargetsForSelection } from '../permissions/document-permissions'
import { documentTextFieldParagraphs } from '../model/document-text-fields'
import { editCodeBlockText } from '../code-blocks/code-blocks'
import { assertDocumentTextSearchScope, createDocumentTextSearcher, type DocumentTextMatchingOptions } from '../compute/document-text-matcher'
export { createDocumentTextSearcher } from '../compute/document-text-matcher'

export interface DocumentSearchOptions extends DocumentTextMatchingOptions {
  selection?: DocumentSelection
}

export interface DocumentSearchMatch {
  target: TextTarget
  start: number
  end: number
}

export interface DocumentSearchTextScope { target: TextTarget; text: string; from: number; to: number }

/** Shared by synchronous API queries and cooperative/Worker search planners. */
export function documentSearchTextScopes(model: DocumentModel, options: DocumentSearchOptions = {}): DocumentSearchTextScope[] {
  const targets = textTargets(model)
  let selectedTableTargets: Set<string> | undefined
  if (options.selection?.tableSelection) {
    try { selectedTableTargets = new Set(documentTableSelectedTextTargets(model, options.selection.tableSelection).map(targetKey)) }
    catch (error) { if (error instanceof RangeError || error instanceof TypeError) return []; throw error }
  }
  // Unlike caret recovery after undo, a missing endpoint is not permission to search a different paragraph.
  if (options.selection && !options.selection.tableSelection && [options.selection.anchor, options.selection.focus].some(point =>
    !targets.some(target => sameTarget(target, point) || !point.cellBlockId && point.row != null
      && target.blockId === point.blockId && target.row === point.row && target.col === (point.col ?? 0)))) return []
  const selection = options.selection && !options.selection.tableSelection ? orderedSelection(model, options.selection) : undefined
  const firstTarget = selection ? targets.findIndex(target => sameTarget(target, selection.start)) : 0
  const lastTarget = selection ? targets.findIndex(target => sameTarget(target, selection.end)) : targets.length - 1
  return targets.flatMap((target, index) => {
    if (index < firstTarget || index > lastTarget || selectedTableTargets && !selectedTableTargets.has(targetKey(target))) return []
    const text = runText(runsForTarget(model, target))
    const from = selection && index === firstTarget ? selection.start.offset : 0
    const to = selection && index === lastTarget ? selection.end.offset : text.length
    assertDocumentTextSearchScope(text, from, to)
    return [{ target, text, from, to }]
  })
}

export function findDocumentMatches(
  model: DocumentModel,
  query: string,
  options: DocumentSearchOptions = {},
): DocumentSearchMatch[] {
  if (!query) return []
  const search = createDocumentTextSearcher(query, options)
  const matches: DocumentSearchMatch[] = []
  for (const scope of documentSearchTextScopes(model, options)) for (const match of search(scope.text, scope.from, scope.to)) {
    matches.push({ target: { ...scope.target }, ...match })
  }
  return matches
}

export function pointForMatch(match: DocumentSearchMatch): { anchor: DocumentPoint; focus: DocumentPoint } {
  return {
    anchor: { ...match.target, offset: match.start },
    focus: { ...match.target, offset: match.end },
  }
}

export function replaceDocumentMatches(
  model: DocumentModel,
  matches: readonly DocumentSearchMatch[],
  replacement: string,
  permissionContext?: DocumentPermissionContext,
  host?: DocumentAuxiliaryBlockHost,
): DocumentSelection | undefined {
  if (!matches.length) return undefined
  const candidate = cloneModel(model), scoped = host ? documentModelForBlockHost(candidate, host, true) : candidate
  const replacementResult = applyDocumentSearchMatchesInScope(scoped, matches, replacement, permissionContext)
  const { originTextEdits, selection } = replacementResult
  if (host) applyDocumentBlockHostModel(candidate, host, scoped)
  const editResult = synchronizeDocumentContentControlsAfterEdit(model, candidate, { origin: 'text-input' })
  const bindings = synchronizeDocumentContentControlBindings(model, candidate, { selection, host: host ?? documentEditingBlockHost(model),
    originTextEdits, editResult, permissionContext })
  if (permissionContext) assertDocumentPermission(model.permissionRules ?? [], permissionContext, 'edit', permissionTargetsForChangedBlocks(model, candidate))
  Object.assign(model, candidate)
  return bindings.selection ?? selection
}

/** The caller owns a detached scope. Multi-story replacement applies every
 * source edit before synchronizing bindings and publishing one transaction. */
export function applyDocumentSearchMatchesInScope(
  scoped: DocumentModel,
  matches: readonly DocumentSearchMatch[],
  replacement: string,
  permissionContext?: DocumentPermissionContext,
): { selection?: DocumentSelection; originTextEdits: DocumentContentControlBindingOriginTextEdit[] } {
  if (typeof replacement !== 'string') throw new TypeError('替换文本必须为字符串。')
  const targets = textTargets(scoped)
  const paragraphs = new Map(documentTextFieldParagraphs(scoped).map(paragraph => [paragraph.block.id, paragraph]))
  const originTextEdits: DocumentContentControlBindingOriginTextEdit[] = []
  const targetOrder = new Map(targets.map((target, index) => [targetKey(target), index]))
  if (matches.length) assertNativeDocumentProtectionAllows(scoped, 'edit')
  const ordered = [...matches].sort((a, b) => {
    const targetDelta = (targetOrder.get(targetKey(b.target)) ?? -1) - (targetOrder.get(targetKey(a.target)) ?? -1)
    return targetDelta || b.start - a.start
  })
  let selection: DocumentSelection | undefined
  for (const match of ordered) {
    const target = targets.find((candidate) => sameTarget(candidate, match.target))
    if (!target || !Number.isSafeInteger(match.start) || !Number.isSafeInteger(match.end)
      || match.start < 0 || match.end <= match.start || match.end > runText(runsForTarget(scoped, target)).length) {
      throw new RangeError('查找结果的文字范围已失效，请重新查找。')
    }
    const range = pointForMatch({ ...match, target })
    const activeContentControlId = resolveDocumentContentControlTextInputId(scoped, range)
    const paragraph = paragraphs.get(target.cellBlockId ?? target.blockId)
    if (!paragraph) throw new RangeError('查找替换的源段落不存在。')
    originTextEdits.push({ startOffset: paragraph.absoluteStart + match.start, endOffset: paragraph.absoluteStart + match.end,
      text: replacement.replace(/\r\n?/g, '\n') })
    if (permissionContext) {
      const targets = permissionTargetsForSelection(scoped, range)
      for (const action of ['view', 'edit'] as const) assertDocumentPermission(scoped.permissionRules ?? [], permissionContext, action, targets)
    }
    selection = editCodeBlockText(scoped, range, { text: replacement }, { activeControlId: activeContentControlId }) ?? executeDocumentCommand(scoped, range, {
      id: 'doc.command.insert-text',
      text: replacement,
      activeContentControlId,
    }, permissionContext)
  }
  return { selection, originTextEdits }
}
