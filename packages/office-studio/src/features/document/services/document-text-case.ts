import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import {
  orderedSelection, runText, runsForTarget, sameTarget, selectionCollapsed, sliceRuns, textTargets,
  type DocumentPoint, type DocumentSelection, type TextTarget,
} from '../model/document-model'
import { documentTableSelectedTextTargets } from '../model/document-table-selection'
import { assertDocumentPermission, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'
import { replaceSelectionText } from './document-text-replacement'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentRunHasNoteReference } from '../model/document-note-reference'

/** ONLYOFFICE Toolbar's five observable choices; independent of SDK enum values. */
export const DOCUMENT_TEXT_CASE_MODES = ['sentence', 'lower', 'upper', 'capitalize', 'toggle'] as const
export type DocumentTextCaseMode = typeof DOCUMENT_TEXT_CASE_MODES[number]
export interface DocumentTextCaseRequest { mode: DocumentTextCaseMode; locale?: string }
interface CaseEdit { target: TextTarget; start: number; end: number; text: string }

export function isDocumentTextCaseMode(value: unknown): value is DocumentTextCaseMode {
  return typeof value === 'string' && DOCUMENT_TEXT_CASE_MODES.some(mode => mode === value)
}

export function assertDocumentTextCaseRequest(request: DocumentTextCaseRequest): void {
  if (!isDocumentTextCaseMode(request.mode) || request.locale !== undefined
    && (typeof request.locale !== 'string' || !request.locale || Intl.getCanonicalLocales(request.locale).length !== 1)) {
    throw new TypeError('更改大小写的模式或语言无效。')
  }
}

const cased = (text: string) => /\p{Cased}/u.test(text)
const upper = (text: string, locale?: string) => locale ? text.toLocaleUpperCase(locale) : text.toUpperCase()
const lower = (text: string, locale?: string) => locale ? text.toLocaleLowerCase(locale) : text.toLowerCase()

function capitalizationCase(text: string, locale?: string) {
  const first = /\p{Cased}/u.exec(text)
  const allUpper = text === upper(text, locale)
  const initialUpper = !first || first[0] === upper(first[0], locale)
  const rest = first ? text.slice(first.index + first[0].length) : ''
  const title = initialUpper && rest.length > 0 && rest === lower(rest, locale)
  return { allUpper, initialUpper, title, regular: allUpper || title || text === lower(text, locale) }
}

/** ONLYOFFICE sdkjs 9d213886, word/Editor/ChangeCase.js: mixed phrases preserve
 * established words such as NASA while normalizing inconsistent word casing. */
function capitalizationWords(text: string, start: number, end: number, locale?: string) {
  const words: Array<{ first: number; end: number; lowerRemainder: boolean }> = []
  let phrase: Array<{ first: number; end: number; regular: boolean; selected: ReturnType<typeof capitalizationCase> }> = []
  function finishPhrase() {
    if (!phrase.length) return
    const titleWithUppercaseTail = phrase[0].selected.title && phrase.slice(1).every(word => word.selected.allUpper)
    const normalizeTitle = !titleWithUppercaseTail && phrase.every(word => word.selected.initialUpper && word.selected.regular)
    for (const word of phrase) words.push({ first: word.first, end: word.end, lowerRemainder: normalizeTitle || !word.regular })
    phrase = []
  }
  for (const word of new Intl.Segmenter(locale, { granularity: 'word' }).segment(text)) {
    if (word.index >= end) break
    if (!word.isWordLike) {
      if (/[\p{P}\r\n\uFFFC]/u.test(word.segment)) finishPhrase()
      continue
    }
    const wordEnd = word.index + word.segment.length
    if (wordEnd <= start) continue
    const first = word.segment.search(/\p{Cased}/u)
    phrase.push({ first: first < 0 ? wordEnd : word.index + first, end: wordEnd,
      regular: capitalizationCase(word.segment, locale).regular,
      selected: capitalizationCase(text.slice(Math.max(start, word.index), Math.min(end, wordEnd)), locale) })
  }
  finishPhrase()
  return words
}

/** Keep source UTF-16 addresses so expansions (ß → SS) can transform anchors. */
export function documentTextCaseEdits(text: string, start: number, end: number, request: DocumentTextCaseRequest): Array<Omit<CaseEdit, 'target'>> {
  assertDocumentTextCaseRequest(request)
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > text.length
    || !isDocumentTextBoundary(text, start) || !isDocumentTextBoundary(text, end)) throw new RangeError('大小写转换的文字范围无效。')
  const capitalized = request.mode === 'capitalize' ? capitalizationWords(text, start, end, request.locale) : []
  const edits: Array<Omit<CaseEdit, 'target'>> = []
  let offset = 0, wordIndex = 0, sentenceStart = true
  for (const char of text) {
    const length = char.length, isCased = cased(char)
    if (offset >= start && offset + length <= end && isCased) {
      let changed: string
      switch (request.mode) {
        case 'upper': changed = upper(char, request.locale); break
        case 'lower': changed = lower(char, request.locale); break
        case 'toggle': changed = char === lower(char, request.locale) ? upper(char, request.locale) : lower(char, request.locale); break
        case 'capitalize': {
          while (capitalized[wordIndex] && capitalized[wordIndex].end <= offset) wordIndex++
          const word = capitalized[wordIndex]
          changed = word?.first === offset ? upper(char, request.locale)
            : word && word.first < offset && word.lowerRemainder ? lower(char, request.locale) : char
          break
        }
        case 'sentence': changed = sentenceStart ? upper(char, request.locale) : lower(char, request.locale); break
      }
      // Unicode lowercasing of a final capital sigma depends on the complete
      // word, including adjacent characters outside the selected run.
      if (changed === 'σ' && char === 'Σ' && request.mode !== 'upper'
        && /\p{Cased}\p{Case_Ignorable}*$/u.test(text.slice(0, offset))
        && !/^\p{Case_Ignorable}*\p{Cased}/u.test(text.slice(offset + length))) changed = 'ς'
      if (changed !== char) edits.push({ start: offset, end: offset + length, text: changed })
    }
    if (isCased) sentenceStart = false
    else if (/[.!?。！？\r\n]/u.test(char)) sentenceStart = true
    offset += length
  }
  return edits
}

function wordSelection(model: DocumentModel, selection: DocumentSelection, locale?: string): DocumentSelection {
  if (!selectionCollapsed(selection)) return selection
  const point = selection.focus, text = runText(runsForTarget(model, point))
  const word = [...new Intl.Segmenter(locale, { granularity: 'word' }).segment(text)]
    .find(word => word.isWordLike && point.offset >= word.index && point.offset <= word.index + word.segment.length)
  return word ? { anchor: { ...point, offset: word.index }, focus: { ...point, offset: word.index + word.segment.length } } : selection
}

function mappedPoint(point: DocumentPoint, edits: readonly CaseEdit[]): DocumentPoint {
  let delta = 0
  for (const edit of edits) {
    if (!sameTarget(point, edit.target) || point.offset <= edit.start) continue
    if (point.offset < edit.end) return { ...point, offset: edit.start + delta + Math.min(point.offset - edit.start, edit.text.length) }
    delta += edit.text.length - (edit.end - edit.start)
  }
  return { ...point, offset: point.offset + delta }
}

/** The caller owns the detached candidate and the single content transaction.
 * Each changed code point uses the existing rich-text mutation, keeping all
 * control, bookmark, comment, field and note-reference transforms authoritative. */
export function changeDocumentTextCase(model: DocumentModel, selection: DocumentSelection, request: DocumentTextCaseRequest,
  context: DocumentPermissionContext, activeContentControlId?: string): DocumentSelection {
  assertDocumentTextCaseRequest(request)
  // Validate the supplied caret before expanding it to a whole word. Otherwise
  // a position inside a surrogate pair could become an apparently valid range.
  assertDocumentTextSelectionEditable(model, selection)
  const range = wordSelection(model, selection, request.locale)
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, range))
  assertDocumentTextSelectionEditable(model, range)
  const ordered = orderedSelection(model, range), all = textTargets(model)
  const selected = range.tableSelection ? documentTableSelectedTextTargets(model, range.tableSelection)
    : all.slice(all.findIndex(target => sameTarget(target, ordered.start)), all.findIndex(target => sameTarget(target, ordered.end)) + 1)
  const edits: CaseEdit[] = []
  for (const target of selected) {
    const runs = runsForTarget(model, target)
    // A note's custom alphabetic mark must not consume a sentence/word initial.
    // Case-ignorable placeholders retain every source UTF-16 address.
    const text = runs.map(run => documentRunHasNoteReference(run) ? '\u2060'.repeat(run.text.length) : run.text).join('')
    const start = !range.tableSelection && sameTarget(target, ordered.start) ? ordered.start.offset : 0
    const end = !range.tableSelection && sameTarget(target, ordered.end) ? ordered.end.offset : text.length
    for (const edit of documentTextCaseEdits(text, start, end, request)) {
      // Displayed reference marks are note entities, not editable prose. Keep
      // custom alphabetic labels consistent with their note model and writer.
      const source = sliceRuns(runs, edit.start, edit.end).find(run => run.text.length > 0)
      if (source && !documentRunHasNoteReference(source)) edits.push({ ...edit, target })
    }
  }
  if (!edits.length) return selection
  const candidate = cloneModel(model)
  for (const edit of [...edits].reverse()) {
    const anchor = { ...edit.target, offset: edit.start }, focus = { ...edit.target, offset: edit.end }
    const runs = sliceRuns(runsForTarget(candidate, edit.target), edit.start, edit.end)
    // A case expansion belongs to the original base character's formatting.
    const first = runs.find(run => run.text.length > 0)
    if (!first) throw new RangeError('大小写转换的源字符已不存在。')
    // sliceRuns also includes empty note/formula entities at this character's
    // leading boundary. Reinsert them unchanged and exactly once; treating the
    // first run as the character would turn a note marker into the new text.
    const replacement = runs.map(run => run === first ? { ...run, text: edit.text } : run)
    replaceSelectionText(candidate, { anchor, focus }, edit.text, undefined, { activeControlId: activeContentControlId }, replacement)
  }
  Object.assign(model, candidate)
  return { ...selection, anchor: mappedPoint(selection.anchor, edits), focus: mappedPoint(selection.focus, edits) }
}
