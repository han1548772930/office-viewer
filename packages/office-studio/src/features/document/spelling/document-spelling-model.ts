import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentModel, InlineRun } from '../../../domain/model'
import { readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import { documentBlockHostId, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { blockAtPoint, documentBlockAncestry, sameTarget, textTargets, type DocumentPoint, type DocumentSelection, type TextTarget } from '../model/document-model'
import { documentModelForBlockHost, documentTextBlockHosts } from '../services/document-block-host'
import { canonicalDocumentSpellingLanguage, documentProofingForParagraph, spellingLanguageOfWord, type DocumentProofingLanguage } from './document-proofing-language'
import { validDocumentGrammarReplacement, type DocumentGrammarExclusions } from './document-grammar-protocol'

export interface DocumentSpellingOptions { enabled: boolean; grammarEnabled?: boolean; ignoreUppercase: boolean; ignoreDigits: boolean; defaultLanguage: string }
export const DEFAULT_DOCUMENT_SPELLING_OPTIONS: Readonly<DocumentSpellingOptions> = Object.freeze({
  enabled: true, grammarEnabled: true, ignoreUppercase: true, ignoreDigits: true, defaultLanguage: 'en-US',
})
export type DocumentSpellingScope = 'current' | 'all'
export interface DocumentSpellingMatch { host?: DocumentAuxiliaryBlockHost; target: TextTarget; start: number; end: number }
export interface DocumentSpellingWord extends DocumentSpellingMatch { word: string; key: string; language: string }
export interface DocumentSpellingIssue extends DocumentSpellingWord {
  id: string; kind?: 'spelling' | 'grammar'; ruleId?: string; category?: string; message?: string; replacements?: readonly string[]
}

export function updateDocumentSpellingOptions(base: DocumentSpellingOptions, patch: Partial<DocumentSpellingOptions>): DocumentSpellingOptions {
  if (!patch || typeof patch !== 'object' || Object.keys(patch).some(key => !Object.hasOwn(DEFAULT_DOCUMENT_SPELLING_OPTIONS, key))) throw new TypeError('拼写选项无效。')
  for (const key of ['enabled', 'grammarEnabled', 'ignoreUppercase', 'ignoreDigits'] as const) {
    if (Object.hasOwn(patch, key) && typeof patch[key] !== 'boolean') throw new TypeError('拼写开关无效。')
  }
  const language = patch.defaultLanguage === undefined ? base.defaultLanguage : canonicalDocumentSpellingLanguage(patch.defaultLanguage)
  if (!language) throw new TypeError('校对语言无效。')
  return { ...base, ...patch, defaultLanguage: language }
}

const WORD_TOKEN = /[\p{L}\p{N}][\p{L}\p{N}\p{M}]*(?:['’ʼ\u2010\u2011-][\p{L}\p{N}][\p{L}\p{N}\p{M}]*)*/u
const WORD = new RegExp(WORD_TOKEN.source, 'gu')
const NETWORK = /(?:[a-z][a-z\d+.-]*:\/\/|www\.)[^\s<>\uFFFC]+|[\p{L}\p{N}._%+\-]+@[\p{L}\p{N}.-]+\.[\p{L}]{2,}/giu
const HARD_BOUNDARY = /[\uFFFC\uFFFD\r\n\t]/u
const MAX_WORD_UTF16 = 80 // UTF-8 needs at most three bytes per UTF-16 code unit in the packed Worker payload.

/** A personal dictionary entry must be one token the spelling scanner can find. */
export function validDocumentSpellingToken(value: string): boolean {
  return value.length <= MAX_WORD_UTF16 && /\p{L}/u.test(value) && WORD_TOKEN.exec(value)?.[0] === value
}

function runLink(run: InlineRun): string {
  const link = run.metadata?.link
  return link && typeof link === 'object' ? JSON.stringify(link) : run.href ?? ''
}
function isSpellingAtom(run: InlineRun): boolean {
  const data = run.metadata
  return !!(data?.noteReference || data?.noteBodyMarker || data?.latexFormula || data?.officeStoryFieldId || data?.officeFieldResultLanguage)
}
function isCaps(word: string, language: string): boolean {
  return word.toLocaleLowerCase(language) !== word && word.toLocaleUpperCase(language) === word
}
export function documentSpellingOccurrenceKey(word: DocumentSpellingWord): string {
  const { host, target, start, end, language, key } = word
  const issue = word as Partial<DocumentSpellingIssue>
  return JSON.stringify([host ? documentBlockHostId(host) : '', target.blockId, target.row ?? -1, target.col ?? -1, target.cellBlockId ?? '', start, end, language, key,
    issue.kind === 'grammar' ? issue.ruleId : ''])
}
export function documentSpellingDictionaryKey(word: Pick<DocumentSpellingWord, 'language' | 'key'>): string {
  const issue = word as Partial<DocumentSpellingIssue>
  if (issue.kind === 'grammar') return JSON.stringify(['grammar', word.language, issue.ruleId])
  return JSON.stringify([word.language, word.key])
}

/** Coordinates are positions in the authored UTF-16 runs, even for emoji, marks, and split styling. */
export function *documentSpellingWordsInRuns(runs: readonly InlineRun[], target: TextTarget, options: DocumentSpellingOptions,
  proofing: (run: InlineRun) => DocumentProofingLanguage, host?: DocumentAuxiliaryBlockHost): Generator<DocumentSpellingWord> {
  if (!options.enabled) return
  let offset = 0, start = 0, chunks: string[] = [], signature = '', proof: DocumentProofingLanguage = {}
  function *flush(): Generator<DocumentSpellingWord> {
    if (!chunks.length) return
    const text = chunks.join(''); chunks = []
    const network = Array.from(text.matchAll(NETWORK))
    let networkIndex = 0
    for (const match of text.matchAll(WORD)) {
      const word = match[0], from = match.index, to = from + word.length
      while (network[networkIndex] && network[networkIndex]!.index + network[networkIndex]![0].length <= from) networkIndex++
      if (network[networkIndex] && network[networkIndex]!.index < to) continue
      if (word.length > MAX_WORD_UTF16 || !/\p{L}/u.test(word) || options.ignoreDigits && /\p{N}/u.test(word)) continue
      const language = spellingLanguageOfWord(word, proof)
      if (options.ignoreUppercase && isCaps(word, language)) continue
      yield { ...(host ? { host } : {}), target, start: start + from, end: start + to, word, key: word.normalize('NFC'), language }
    }
  }
  for (const run of runs) {
    const from = offset; offset += run.text.length
    if (isSpellingAtom(run)) { yield* flush(); continue }
    if (!run.text) continue
    const current = proofing(run), key = JSON.stringify([current.language, current.eastAsia, current.bidi, current.noProof === true, runLink(run)])
    if (signature !== key) { yield* flush(); signature = key; proof = current }
    if (current.noProof) continue
    // Atom markers also occur in legacy mixed runs. They split words and retain their offsets.
    let chunkStart = 0
    for (const part of run.text.split(HARD_BOUNDARY)) {
      if (chunkStart > 0) yield* flush()
      if (part) { if (!chunks.length) start = from + chunkStart; chunks.push(part) }
      chunkStart += part.length + 1
    }
  }
  yield* flush()
}

export function documentSpellingSelection(word: DocumentSpellingMatch): DocumentSelection {
  return { anchor: { ...word.target, offset: word.start }, focus: { ...word.target, offset: word.end } }
}
export function documentSpellingWordAt<T extends DocumentSpellingWord>(words: readonly T[], point: DocumentPoint, host?: DocumentAuxiliaryBlockHost): T | undefined {
  return words.find(word => sameDocumentBlockHost(word.host, host) && sameTarget(word.target, point) && word.start <= point.offset
    && (word.end > point.offset || (word as Partial<DocumentSpellingIssue>).kind === 'grammar' && word.start === word.end && word.start === point.offset))
}
export function documentSpellingScope(model: DocumentModel, host?: DocumentAuxiliaryBlockHost): DocumentModel {
  return host ? documentModelForBlockHost(model, host) : model
}

export function *documentSpellingWords(model: DocumentModel, options: DocumentSpellingOptions, host?: DocumentAuxiliaryBlockHost,
  canView?: (model: DocumentModel, target: TextTarget) => boolean, restrictTarget?: TextTarget): Generator<DocumentSpellingWord> {
  if (!options.enabled) return
  const scoped = documentSpellingScope(model, host)
  for (const target of restrictTarget ? [restrictTarget] : textTargets(scoped)) {
    const ancestry = documentBlockAncestry(scoped, target.cellBlockId ?? target.blockId)
    const block = blockAtPoint(scoped, target)
    if (!block || !ancestry || ancestry.some(parent => parent.type === DocBlockType.Code) || readOfficeEmbeddedDocBlock(block.metadata) || canView?.(scoped, target) === false) continue
    yield* documentSpellingWordsInRuns(block.runs, target, options, documentProofingForParagraph(model, block, options.defaultLanguage), host)
  }
}

export function *documentSpellingWordsAcrossStories(model: DocumentModel, options: DocumentSpellingOptions,
  canView?: (model: DocumentModel, target: TextTarget) => boolean): Generator<DocumentSpellingWord> {
  if (!options.enabled) return
  for (const host of documentTextBlockHosts(model)) yield* documentSpellingWords(model, options, host, canView)
}

export class DocumentSpellingIgnores {
  private revision = -1
  private readonly once = new Set<string>()
  private readonly all = new Set<string>()
  private readonly grammarOnce = new Map<string, DocumentSpellingIssue>()
  useRevision(revision: number): void { if (revision !== this.revision) { this.revision = revision; this.once.clear(); this.grammarOnce.clear() } }
  add(word: DocumentSpellingWord, all: boolean): void {
    if (all) this.all.add(documentSpellingDictionaryKey(word))
    else {
      const key = documentSpellingOccurrenceKey(word)
      this.once.add(key)
      if ((word as DocumentSpellingIssue).kind === 'grammar') this.grammarOnce.set(key, word as DocumentSpellingIssue)
    }
  }
  has(word: DocumentSpellingWord): boolean {
    return this.all.has(documentSpellingDictionaryKey(word)) || this.once.has(documentSpellingOccurrenceKey(word))
  }
  grammarExclusions(segment: DocumentSpellingMatch & { language: string }): DocumentGrammarExclusions {
    const rules: string[] = [], ranges: Array<{ start: number; end: number; ruleId: string }> = []
    for (const key of this.all) {
      const value: unknown = JSON.parse(key)
      if (Array.isArray(value) && value[0] === 'grammar' && value[1] === segment.language && typeof value[2] === 'string') rules.push(value[2])
    }
    for (const issue of this.grammarOnce.values()) if (sameDocumentBlockHost(issue.host, segment.host) && sameTarget(issue.target, segment.target)
      && issue.language === segment.language && issue.start >= segment.start && issue.end <= segment.end && issue.ruleId) {
      ranges.push({ start: issue.start - segment.start, end: issue.end - segment.start, ruleId: issue.ruleId })
    }
    return { rules, ranges }
  }
}

/** Keep Hunspell's order, dedupe canonical equivalents, and exclude the original and atom/control text. */
export function documentSpellingCandidates(word: DocumentSpellingWord, values: readonly string[]): string[] {
  const seen = new Set([word.key]), result: string[] = []
  for (const value of values) {
    if (!validDocumentSpellingReplacement(value)) continue
    const key = value.normalize('NFC')
    if (seen.has(key)) continue
    seen.add(key); result.push(value)
    if (result.length >= 12) break
  }
  return result
}
export function validDocumentSpellingReplacement(value: unknown): value is string {
  return typeof value === 'string' && value.length <= 160 && value.trim() === value && /\p{L}/u.test(value)
    && !/[\p{Cc}\p{Cs}\r\n\u2028\u2029\uFFFC\uFFFD]/u.test(value)
}

/** Grammar can remove punctuation or whitespace; dictionary entries retain their stricter contract. */
export function validDocumentProofingReplacement(issue: DocumentSpellingIssue, value: unknown): value is string {
  return issue.kind === 'grammar' ? validDocumentGrammarReplacement(value) : validDocumentSpellingReplacement(value)
}
