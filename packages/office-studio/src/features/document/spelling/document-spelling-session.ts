import type { DocumentModel } from '../../../domain/model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import type { TextTarget } from '../model/document-model'
import { DEFAULT_DOCUMENT_SPELLING_OPTIONS, DocumentSpellingIgnores, documentSpellingCandidates, documentSpellingDictionaryKey,
  documentSpellingOccurrenceKey, documentSpellingWords, documentSpellingWordsAcrossStories, updateDocumentSpellingOptions,
  type DocumentSpellingIssue, type DocumentSpellingOptions, type DocumentSpellingScope, type DocumentSpellingWord } from './document-spelling-model'
import { EMPTY_DOCUMENT_SPELLING_PERSONAL_DICTIONARY, type DocumentSpellingPersonalDictionaryView, type DocumentSpellingPersonalLexicon } from './document-spelling-personal-dictionary'
import { MAX_DOCUMENT_SPELLING_BATCH_WORDS } from './document-spelling-protocol'
import type { DocumentSpellingLexicon } from './document-spelling-worker-client'
import { documentGrammarSegments, documentGrammarSegmentsAcrossStories } from './document-grammar-segments'
import { documentGrammarLanguageAvailable, validDocumentGrammarResult } from './document-grammar-protocol'

export interface DocumentSpellingContext {
  unitId: string; userId: string; revision: number; historyGeneration: number; model: DocumentModel; host?: DocumentAuxiliaryBlockHost; scope?: DocumentSpellingScope
  canView?: (model: DocumentModel, target: TextTarget) => boolean
  isCurrent: () => boolean
}
export interface DocumentSpellingState {
  status: 'idle' | 'disabled' | 'checking' | 'ready' | 'error'
  scope: DocumentSpellingScope
  options: Readonly<DocumentSpellingOptions>
  issues: readonly DocumentSpellingIssue[]
  personalDictionary: DocumentSpellingPersonalDictionaryView
  availableLanguages: readonly string[]
  missingLanguages: readonly string[]
  failedLanguages: readonly { language: string; message: string }[]
  truncated: boolean
  grammar: DocumentGrammarCoverage
  error?: string
}
export interface DocumentGrammarCoverage {
  checkedSegments: number; skippedSegments: number; truncated: boolean
  unsupportedLanguages: readonly string[]; failedLanguages: readonly { language: string; message: string }[]
}
const EMPTY_GRAMMAR_COVERAGE: DocumentGrammarCoverage = Object.freeze({ checkedSegments: 0, skippedSegments: 0, truncated: false,
  unsupportedLanguages: Object.freeze([]), failedLanguages: Object.freeze([]) })
export const EMPTY_DOCUMENT_SPELLING_STATE: DocumentSpellingState = Object.freeze({ status: 'idle', scope: 'current', options: DEFAULT_DOCUMENT_SPELLING_OPTIONS,
  issues: Object.freeze([]), personalDictionary: EMPTY_DOCUMENT_SPELLING_PERSONAL_DICTIONARY, availableLanguages: Object.freeze([]), missingLanguages: Object.freeze([]), failedLanguages: Object.freeze([]), truncated: false, grammar: EMPTY_GRAMMAR_COVERAGE })
const MAX_ISSUES = 2_000
const MAX_RESULT_CACHE = 40_000
const SCAN_INTERVAL = 160
let nextSpellingSessionId = 0
function sameSpellingSnapshot(a: DocumentSpellingContext | undefined, b: DocumentSpellingContext): a is DocumentSpellingContext {
  return !!a && a.unitId === b.unitId && a.userId === b.userId && a.model === b.model && a.revision === b.revision
    && a.historyGeneration === b.historyGeneration
}
function sameScope(a: DocumentSpellingContext | undefined, b: DocumentSpellingContext): boolean {
  return sameSpellingSnapshot(a, b) && (a.scope ?? 'current') === (b.scope ?? 'current')
    && (b.scope === 'all' || sameDocumentBlockHost(a.host, b.host))
}
function nextTurn(): Promise<void> { return new Promise(resolve => setTimeout(resolve, 0)) }
function issueFor(word: DocumentSpellingWord, session: number, generation: number, index: number): DocumentSpellingIssue {
  return Object.freeze({ ...word, target: Object.freeze({ ...word.target }), ...(word.host ? { host: Object.freeze({ ...word.host }) } : {}), id: `${session}:${generation}:${index}` })
}

/** One editable unit owns its state. Its session (and Worker cache) never publishes an older version. */
export class DocumentSpellingSession {
  private readonly sessionId = ++nextSpellingSessionId
  private context?: DocumentSpellingContext
  private userId?: string
  private personal?: DocumentSpellingPersonalLexicon
  private view: DocumentSpellingState = EMPTY_DOCUMENT_SPELLING_STATE
  private sequence = 0
  private ignores = new DocumentSpellingIgnores()
  private readonly cache = new Map<string, boolean>()
  private readonly listeners = new Set<(state: DocumentSpellingState) => void>()
  private controller?: AbortController
  private suggestion?: AbortController
  private work?: Promise<DocumentSpellingState>
  private closed = false

  private readonly lexicon: DocumentSpellingLexicon
  private readonly personalLexicon?: (userId: string) => DocumentSpellingPersonalLexicon
  constructor(lexicon: DocumentSpellingLexicon,
    personalLexicon?: (userId: string) => DocumentSpellingPersonalLexicon) {
    this.lexicon = lexicon
    this.personalLexicon = personalLexicon
  }

  get state(): DocumentSpellingState { return this.view }
  get options(): Readonly<DocumentSpellingOptions> { return this.view.options }
  visibleState(userId: string): DocumentSpellingState {
    return !this.closed && this.userId === userId && (!this.context || this.context.isCurrent()) ? this.view : EMPTY_DOCUMENT_SPELLING_STATE
  }
  subscribe(listener: (state: DocumentSpellingState) => void): () => void {
    this.listeners.add(listener); listener(this.view)
    return () => { this.listeners.delete(listener) }
  }
  pause(): void {
    this.invalidate(); this.context = undefined; this.personal = undefined
    this.lexicon.reset?.()
    this.publish({ ...EMPTY_DOCUMENT_SPELLING_STATE, options: this.options })
  }
  dispose(): void {
    this.closed = true; this.pause(); this.cache.clear(); this.listeners.clear(); this.lexicon.dispose()
  }

  scan(context: DocumentSpellingContext, options: { refresh?: boolean; debounce?: boolean } = {}): Promise<DocumentSpellingState> {
    if (this.closed || !context.isCurrent()) return Promise.resolve(EMPTY_DOCUMENT_SPELLING_STATE)
    const personal = this.personalLexicon?.(context.userId)
    if (!options.refresh && personal === this.personal && this.context?.isCurrent() && sameScope(this.context, context)) return this.work ?? Promise.resolve(this.view)
    this.invalidate()
    this.personal = personal
    let preferences = this.options
    if (this.userId !== context.userId) {
      this.lexicon.reset?.()
      this.userId = context.userId; this.ignores = new DocumentSpellingIgnores(); this.cache.clear(); preferences = DEFAULT_DOCUMENT_SPELLING_OPTIONS
    }
    this.ignores.useRevision(context.revision)
    this.context = context
    const generation = this.sequence
    const base: DocumentSpellingState = { ...EMPTY_DOCUMENT_SPELLING_STATE, scope: context.scope ?? 'current', options: preferences, status: preferences.enabled ? 'checking' : 'disabled',
      personalDictionary: personal?.view ?? EMPTY_DOCUMENT_SPELLING_PERSONAL_DICTIONARY }
    this.publish(base)
    if (this.context !== context || generation !== this.sequence || !context.isCurrent()) return Promise.resolve(EMPTY_DOCUMENT_SPELLING_STATE)
    if (!preferences.enabled) return Promise.resolve(this.view)
    const controller = new AbortController()
    this.controller = controller
    const job = this.compute(context, generation, controller.signal, options.debounce === true, preferences, base.personalDictionary, personal)
      .catch(error => {
        if (this.isCurrent(context, generation, controller.signal)) this.publish({ ...base, status: 'error', error: error instanceof Error ? error.message : '文档校对未完成。' })
        return this.isCurrent(context, generation, controller.signal) ? this.view : EMPTY_DOCUMENT_SPELLING_STATE
      }).finally(() => { if (this.work === job) this.work = undefined })
    this.work = job
    return job
  }
  refreshPersonalDictionary(userId: string): void {
    if (this.context?.userId !== userId) return
    if (!this.context.isCurrent()) { this.pause(); return }
    void this.scan(this.context, { refresh: true })
  }
  configure(context: DocumentSpellingContext, patch: Partial<DocumentSpellingOptions>): Promise<DocumentSpellingState> {
    const sameUser = this.userId === context.userId
    const options = Object.freeze(updateDocumentSpellingOptions(sameUser ? this.options : DEFAULT_DOCUMENT_SPELLING_OPTIONS, patch))
    if (this.closed || !context.isCurrent()) return Promise.resolve(EMPTY_DOCUMENT_SPELLING_STATE)
    if (!sameUser) { this.lexicon.reset?.(); this.userId = context.userId; this.ignores = new DocumentSpellingIgnores(); this.cache.clear() }
    this.publish({ ...EMPTY_DOCUMENT_SPELLING_STATE, options })
    return this.scan(context, { refresh: true })
  }
  requireIssue(context: DocumentSpellingContext, id: string): DocumentSpellingIssue {
    const scan = this.context
    if (this.closed || !sameSpellingSnapshot(scan, context) || !scan.isCurrent() || !context.isCurrent()
      || scan.scope !== 'all' && !sameDocumentBlockHost(scan.host, context.host)) throw new Error('文字或校对语言已更改，请重新检查。')
    const issue = this.view.issues.find(item => item.id === id)
    if (!issue || !sameDocumentBlockHost(issue.host, context.host) || this.ignores.has(issue)) throw new Error('该拼写标记已失效，请重新检查。')
    const key = documentSpellingOccurrenceKey(issue)
    const current = issue.kind === 'grammar'
      ? [...documentGrammarSegments(context.model, this.options, context.host, context.canView, issue.target)]
        .some(segment => !segment.oversized && segment.language === issue.language && issue.start >= segment.start && issue.end <= segment.end
          && segment.text.slice(issue.start - segment.start, issue.end - segment.start) === issue.word)
      : [...documentSpellingWords(context.model, this.options, context.host, context.canView, issue.target)]
        .some(word => documentSpellingOccurrenceKey(word) === key && word.word === issue.word)
    if (!current) throw new Error('原词或其范围已更改，请重新检查。')
    return issue
  }
  async suggestions(context: DocumentSpellingContext, id: string): Promise<string[]> {
    const issue = this.requireIssue(context, id), generation = this.sequence
    this.suggestion?.abort()
    if (issue.kind === 'grammar') return [...(issue.replacements ?? [])]
    const controller = new AbortController()
    this.suggestion = controller
    try {
      const data = await this.lexicon.suggest(issue.language, issue.key, controller.signal)
      if (!this.isCurrent(this.context, generation, controller.signal) || !context.isCurrent() || this.ignores.has(issue)) return []
      return documentSpellingCandidates(issue, data)
    } catch (error) {
      if (controller.signal.aborted || !context.isCurrent()) return []
      throw error
    } finally { if (this.suggestion === controller) this.suggestion = undefined }
  }
  ignore(context: DocumentSpellingContext, id: string, all: boolean): boolean {
    if (typeof all !== 'boolean') throw new TypeError('拼写忽略模式无效。')
    const issue = this.requireIssue(context, id)
    this.ignores.add(issue, all)
    this.suggestion?.abort()
    this.publish({ ...this.view, issues: this.view.issues.filter(word => !this.ignores.has(word)) })
    if (this.view.truncated && this.context) void this.scan(this.context, { refresh: true, debounce: true })
    return true
  }

  private invalidate(): void {
    this.sequence++
    this.controller?.abort(); this.controller = undefined
    this.suggestion?.abort(); this.suggestion = undefined
    this.work = undefined
  }
  private isCurrent(context: DocumentSpellingContext | undefined, generation: number, signal: AbortSignal): context is DocumentSpellingContext {
    return !this.closed && !signal.aborted && this.sequence === generation && this.context === context && context?.isCurrent() === true
  }
  private publish(state: DocumentSpellingState): void {
    this.view = Object.freeze({ ...state, issues: Object.freeze(state.issues), availableLanguages: Object.freeze([...(this.lexicon.languages?.() ?? state.availableLanguages)]), missingLanguages: Object.freeze(state.missingLanguages),
      failedLanguages: Object.freeze(state.failedLanguages), grammar: Object.freeze({ ...state.grammar,
        unsupportedLanguages: Object.freeze([...state.grammar.unsupportedLanguages]), failedLanguages: Object.freeze([...state.grammar.failedLanguages]) }) })
    for (const listener of this.listeners) listener(this.view)
  }
  private async compute(context: DocumentSpellingContext, generation: number, signal: AbortSignal, debounce: boolean,
    options: Readonly<DocumentSpellingOptions>, personalDictionary: DocumentSpellingPersonalDictionaryView,
    personal?: DocumentSpellingPersonalLexicon): Promise<DocumentSpellingState> {
    if (debounce) await new Promise(resolve => setTimeout(resolve, SCAN_INTERVAL))
    if (!this.isCurrent(context, generation, signal)) return EMPTY_DOCUMENT_SPELLING_STATE
    const issues: DocumentSpellingIssue[] = [], missing = new Set<string>(), failed = new Map<string, string>()
    let batch: DocumentSpellingWord[] = [], visited = 0, truncated = false
    const inspect = async (words: readonly DocumentSpellingWord[]) => {
      const groups = new Map<string, Map<string, string>>()
      for (const word of words) {
        if (!this.lexicon.has(word.language)) { missing.add(word.language); continue }
        const key = documentSpellingDictionaryKey(word)
        if (this.cache.has(key) || failed.has(word.language)) continue
        let group = groups.get(word.language)
        if (!group) { group = new Map(); groups.set(word.language, group) }
        group.set(key, word.key)
      }
      for (const [language, entries] of groups) {
        try {
          const flags = await this.lexicon.check(language, [...entries.values()], signal)
          if (!this.isCurrent(context, generation, signal)) return
          if (flags.length !== entries.size) throw new TypeError('词典检查结果数量与输入不符。')
          let index = 0
          for (const key of entries.keys()) this.cache.set(key, flags[index++] === 1)
        } catch (error) {
          if (!this.isCurrent(context, generation, signal)) return
          failed.set(language, error instanceof Error ? error.message : '词典加载失败。')
        }
      }
      if (!this.isCurrent(context, generation, signal)) return
      for (const word of words) if (this.cache.get(documentSpellingDictionaryKey(word)) === false && !this.ignores.has(word)) {
        if (issues.length === MAX_ISSUES) { truncated = true; break }
        issues.push(issueFor(word, this.sessionId, generation, issues.length))
      }
      while (this.cache.size > MAX_RESULT_CACHE) this.cache.delete(this.cache.keys().next().value!)
    }
    const words = context.scope === 'all' ? documentSpellingWordsAcrossStories(context.model, options, context.canView)
      : documentSpellingWords(context.model, options, context.host, context.canView)
    for (const word of words) {
      if (!this.ignores.has(word) && !personal?.has(word)) batch.push(word)
      if (++visited !== MAX_DOCUMENT_SPELLING_BATCH_WORDS) continue
      if (batch.length) await inspect(batch)
      batch = []; visited = 0
      if (truncated || !this.isCurrent(context, generation, signal)) break
      await nextTurn()
    }
    if (batch.length && this.isCurrent(context, generation, signal)) await inspect(batch)
    if (!this.isCurrent(context, generation, signal)) return EMPTY_DOCUMENT_SPELLING_STATE
    const grammar = await this.inspectGrammar(context, generation, signal, options, issues)
    if (!this.isCurrent(context, generation, signal)) return EMPTY_DOCUMENT_SPELLING_STATE
    this.publish({ status: 'ready', scope: context.scope ?? 'current', options, issues, personalDictionary, availableLanguages: this.view.availableLanguages,
      missingLanguages: [...missing].sort(), failedLanguages: [...failed].map(([language, message]) => Object.freeze({ language, message })), truncated: truncated || grammar.truncated, grammar })
    return this.isCurrent(context, generation, signal) ? this.view : EMPTY_DOCUMENT_SPELLING_STATE
  }

  private async inspectGrammar(context: DocumentSpellingContext, generation: number, signal: AbortSignal,
    options: Readonly<DocumentSpellingOptions>, issues: DocumentSpellingIssue[]): Promise<DocumentGrammarCoverage> {
    if (options.grammarEnabled === false) return EMPTY_GRAMMAR_COVERAGE
    const unsupported = new Set<string>(), failed = new Map<string, string>()
    let checkedSegments = 0, skippedSegments = 0, truncated = false
    const segments = context.scope === 'all' ? documentGrammarSegmentsAcrossStories(context.model, options, context.canView)
      : documentGrammarSegments(context.model, options, context.host, context.canView)
    for (const segment of segments) {
      if (!this.isCurrent(context, generation, signal)) return EMPTY_GRAMMAR_COVERAGE
      if (!documentGrammarLanguageAvailable(segment.language) || !this.lexicon.grammar) { unsupported.add(segment.language); continue }
      if (segment.oversized) { skippedSegments++; continue }
      if (failed.has(segment.language)) { skippedSegments++; continue }
      if (issues.length >= MAX_ISSUES) { truncated = true; break }
      try {
        const result = await this.lexicon.grammar(segment.language, segment.text, { unitId: context.unitId, revision: context.revision }, signal, this.ignores.grammarExclusions(segment))
        if (!this.isCurrent(context, generation, signal)) return EMPTY_GRAMMAR_COVERAGE
        if (!validDocumentGrammarResult(result, segment.text.length)) throw new TypeError('语法校对结果无效。')
        checkedSegments++; truncated ||= result.truncated
        for (const diagnostic of result.issues) {
          // Engine coordinates are original UTF-16; no normalized or reconstructed source is published.
          const word = segment.text.slice(diagnostic.start, diagnostic.end)
          const issue: DocumentSpellingIssue = { host: segment.host, target: segment.target, start: segment.start + diagnostic.start,
            end: segment.start + diagnostic.end, word, key: word.normalize('NFC'), language: segment.language, kind: 'grammar',
            ruleId: diagnostic.ruleId, category: diagnostic.category, message: diagnostic.message,
            replacements: Object.freeze([...diagnostic.replacements]), id: '' }
          if (this.ignores.has(issue)) continue
          if (issues.length >= MAX_ISSUES) { truncated = true; break }
          issues.push(issueFor(issue, this.sessionId, generation, issues.length))
        }
      } catch (error) {
        if (!this.isCurrent(context, generation, signal)) return EMPTY_GRAMMAR_COVERAGE
        failed.set(segment.language, error instanceof Error ? error.message : '语法校对未完成。')
      }
      await nextTurn()
    }
    return { checkedSegments, skippedSegments, truncated, unsupportedLanguages: [...unsupported].sort(),
      failedLanguages: [...failed].map(([language, message]) => Object.freeze({ language, message })) }
  }
}
