import type { DocumentModel } from '../../../domain/model'
import { getLatexFormula } from '../latex/latex-formula'
import type { DocumentLayout } from '../layout/document-layout-types'
import { runsForTarget, targetKey, type DocumentSelection } from '../model/document-model'
import { permissionTargetsForSelection, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentSearchTextScopes } from './document-search'

export interface DocumentTextStatistics {
  words: number
  charactersWithoutSpaces: number
  charactersWithSpaces: number
  paragraphs: number
  nonAsianWords: number
  asianCharactersAndKoreanWords: number
}

export interface DocumentPhysicalStatistics {
  pages: number
  lines: number
}

const eastAsian = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Bopomofo}\u3000-\u303F\uFF00-\uFFEF]/u
const korean = /\p{Script=Hangul}/u
const control = /^[\r\n\uFFFC\x00-\x08\x0b\x0c\x0e-\x1f]+$/u
const whitespace = /^\s+$/u
const yieldUnits = 20_000

function documentStatisticsScopes(model: DocumentModel, selection?: DocumentSelection, permission?: DocumentPermissionContext) {
  const rules = model.permissionRules ?? []
  if (permission && !resolveDocumentPermission(rules, permission, 'view').allowed) return []
  const scopes = documentSearchTextScopes(model, { selection })
  if (!permission || !rules.some(rule => rule.action === 'view' && rule.scope !== 'document')) return scopes
  return scopes.filter(scope => resolveDocumentPermission(rules, permission, 'view', permissionTargetsForSelection(model, {
    anchor: { ...scope.target, offset: scope.from }, focus: { ...scope.target, offset: scope.to },
  })).allowed)
}

/** Logical paragraphs and table cells retain their normal selection ordering.
 * Drawing and note atoms remain word separators even though they are not text. */
export function* documentStatisticsFragments(model: DocumentModel, selection?: DocumentSelection,
  permission?: DocumentPermissionContext): Generator<string> {
  for (const scope of documentStatisticsScopes(model, selection, permission)) {
    const parts: string[] = []
    let offset = 0
    for (const run of runsForTarget(model, scope.target)) {
      const end = offset + run.text.length
      const startInRun = Math.max(scope.from - offset, 0), endInRun = Math.min(scope.to - offset, run.text.length)
      if (startInRun < endInRun) {
        const formula = getLatexFormula(run)
        if (formula) parts.push(formula.latex)
        else if (run.metadata?.note !== undefined || run.metadata?.noteReference !== undefined) parts.push('\uFFFC')
        else parts.push(run.text.slice(startInRun, endInRun))
      }
      offset = end
      if (offset >= scope.to) break
    }
    yield parts.join('')
  }
}

export async function calculateDocumentTextStatistics(fragments: Iterable<string>, locale?: string,
  signal?: AbortSignal): Promise<DocumentTextStatistics> {
  const graphemes = new Intl.Segmenter(locale, { granularity: 'grapheme' })
  const words = new Intl.Segmenter(locale, { granularity: 'word' })
  const result: DocumentTextStatistics = { words: 0, charactersWithoutSpaces: 0, charactersWithSpaces: 0, paragraphs: 0,
    nonAsianWords: 0, asianCharactersAndKoreanWords: 0 }
  let units = 0
  const yieldExecution = async () => {
    signal?.throwIfAborted()
    units = 0
    await new Promise<void>(resolve => globalThis.setTimeout(resolve, 0))
    signal?.throwIfAborted()
  }
  await yieldExecution()
  for (const fragment of fragments) {
    signal?.throwIfAborted()
    let hasText = false
    for (const { segment } of graphemes.segment(fragment)) {
      if (!control.test(segment)) {
        result.charactersWithSpaces++
        if (!whitespace.test(segment)) { result.charactersWithoutSpaces++; hasText = true }
        if (eastAsian.test(segment)) result.asianCharactersAndKoreanWords++
      }
      units += segment.length
      if (units >= yieldUnits) await yieldExecution()
    }
    if (hasText) result.paragraphs++
    for (const word of words.segment(fragment)) {
      if (word.isWordLike && !eastAsian.test(word.segment)) {
        if (korean.test(word.segment)) result.asianCharactersAndKoreanWords++
        else result.nonAsianWords++
      }
      units += word.segment.length
      if (units >= yieldUnits) await yieldExecution()
    }
  }
  signal?.throwIfAborted()
  result.words = result.nonAsianWords + result.asianCharactersAndKoreanWords
  return result
}

export function documentPhysicalStatistics(layout: DocumentLayout, model: DocumentModel,
  selection?: DocumentSelection, permission?: DocumentPermissionContext): DocumentPhysicalStatistics {
  const rules = model.permissionRules ?? []
  if (permission && !resolveDocumentPermission(rules, permission, 'view').allowed) return { pages: 0, lines: 0 }
  if (!selection && (!permission || !rules.some(rule => rule.action === 'view' && rule.scope !== 'document'))) {
    return { pages: layout.pages.length, lines: layout.lines.length }
  }
  const scopes = new Map(documentStatisticsScopes(model, selection, permission).map(scope => [targetKey(scope.target), scope]))
  const pages = new Set<number>()
  let lines = 0
  for (const line of layout.lines) {
    const scope = scopes.get(targetKey(line.target))
    if (!scope || selection && (line.start >= scope.to || line.end <= scope.from)) continue
    lines++
    pages.add(line.page)
  }
  return { pages: selection ? pages.size : layout.pages.length, lines }
}
