import type { DocumentModel } from '../../../domain/model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { sameTarget, targetKey, textTargets, type DocumentSelection } from '../model/document-model'
import { documentModelForBlockHost, documentModelForStoredBlockHost } from '../services/document-block-host'
import { documentContentSearchHosts, type DocumentContentSearchMatch } from '../services/document-content-search'

export function documentSearchMatchIndex(matches: readonly DocumentContentSearchMatch[], selection: DocumentSelection,
  host?: DocumentAuxiliaryBlockHost): number {
  if (selection.tableSelection) return -1
  return matches.findIndex(match => sameDocumentBlockHost(match.host, host)
    && sameTarget(match.target, selection.anchor) && sameTarget(match.target, selection.focus)
    && match.start === Math.min(selection.anchor.offset, selection.focus.offset) && match.end === Math.max(selection.anchor.offset, selection.focus.offset))
}

/** Source host order remains deterministic when the current host has no hits.
 * Page affinity is view state and does not change a text match's identity. */
export function adjacentDocumentSearchMatch(model: DocumentModel, matches: readonly DocumentContentSearchMatch[],
  selection: DocumentSelection, host: DocumentAuxiliaryBlockHost | undefined, direction: -1 | 1, stored = false): DocumentContentSearchMatch | undefined {
  if (!matches.length) return undefined
  const selected = documentSearchMatchIndex(matches, selection, host)
  if (selected >= 0) return matches[(selected + direction + matches.length) % matches.length]
  const hosts = documentContentSearchHosts(model), currentHostIndex = hosts.findIndex(candidate => sameDocumentBlockHost(candidate, host))
  const source = host ? (stored ? documentModelForStoredBlockHost : documentModelForBlockHost)(model, host) : model
  const targets = textTargets(source), targetOrder = new Map(targets.map((target, index) => [targetKey(target), index]))
  const anchorIndex = targetOrder.get(targetKey(selection.anchor)) ?? -1, focusIndex = targetOrder.get(targetKey(selection.focus)) ?? -1
  const anchorFirst = anchorIndex < focusIndex || anchorIndex === focusIndex && selection.anchor.offset <= selection.focus.offset
  // A forward search starts after the range; a backward search starts before it, regardless of drag direction.
  const edge = (direction > 0) === anchorFirst ? selection.focus : selection.anchor
  const currentTargetIndex = targetOrder.get(targetKey(edge)) ?? -1
  const eligible = (match: DocumentContentSearchMatch) => {
    const hostIndex = hosts.findIndex(candidate => sameDocumentBlockHost(candidate, match.host))
    if (!sameDocumentBlockHost(host, match.host)) return direction > 0 ? hostIndex > currentHostIndex : hostIndex < currentHostIndex
    const matchTargetIndex = targetOrder.get(targetKey(match.target)) ?? -1
    return direction > 0 ? matchTargetIndex > currentTargetIndex || matchTargetIndex === currentTargetIndex && match.start >= edge.offset
      : matchTargetIndex < currentTargetIndex || matchTargetIndex === currentTargetIndex && match.end <= edge.offset
  }
  return direction > 0 ? matches.find(eligible) ?? matches[0] : [...matches].reverse().find(eligible) ?? matches.at(-1)
}
