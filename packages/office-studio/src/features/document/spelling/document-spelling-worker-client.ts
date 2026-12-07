import { documentSpellingDictionaries, type DocumentSpellingWorkerOptions } from './document-spelling-dictionaries'
import { DOCUMENT_SPELLING_TASK_TIMEOUT, MAX_DOCUMENT_SPELLING_WORD_BYTES, packDocumentSpellingWords, type DocumentSpellingWorkerRequest, type DocumentSpellingWorkerReply, type DocumentSpellingWorkerMetrics } from './document-spelling-protocol'
import { createWasmTaskControl, matchesWasmTaskControl } from '../../../platform/wasm/task-protocol'
import { DOCUMENT_GRAMMAR_BUDGET, DOCUMENT_GRAMMAR_MAX_UNITS, EMPTY_DOCUMENT_GRAMMAR_EXCLUSIONS, documentGrammarLanguageAvailable, validDocumentGrammarResult,
  validDocumentGrammarExclusions, type DocumentGrammarExclusions, type DocumentGrammarResult, type DocumentGrammarSnapshot } from './document-grammar-protocol'

interface Pending { language: string; type: 'checked' | 'suggestions' | 'grammar'; resolve: (reply: DocumentSpellingWorkerReply) => void; reject: (error: unknown) => void }
export interface DocumentSpellingLexicon {
  languages?(): readonly string[]
  has(language: string): boolean
  check(language: string, words: readonly string[], signal?: AbortSignal): Promise<Uint8Array>
  suggest(language: string, word: string, signal?: AbortSignal): Promise<string[]>
  grammar?(language: string, text: string, snapshot: DocumentGrammarSnapshot, signal?: AbortSignal, exclusions?: DocumentGrammarExclusions): Promise<DocumentGrammarResult>
  reset?(): void
  dispose(): void
}

type Job = Exclude<DocumentSpellingWorkerRequest, { type: 'cancel' }>
type Payload = Pick<Extract<Job, { type: 'check' }>, 'type' | 'text' | 'offsets'> | Pick<Extract<Job, { type: 'suggest' }>, 'type' | 'word'>
  | Pick<Extract<Job, { type: 'grammar' }>, 'type' | 'text' | 'context' | 'exclusions'>
const abortError = (signal?: AbortSignal) => signal?.reason ?? new DOMException('拼写检查已取消。', 'AbortError')

export class DocumentSpellingWorker implements DocumentSpellingLexicon {
  private readonly source: ReturnType<typeof documentSpellingDictionaries>
  private readonly wasmModuleUrl: string
  private readonly pending = new Map<number, Pending>()
  private worker?: Worker
  private nextId = 0
  private closed = false
  lastMetrics?: DocumentSpellingWorkerMetrics

  private readonly options: DocumentSpellingWorkerOptions
  constructor(options: DocumentSpellingWorkerOptions = {}) {
    this.options = options

    const base = new URL(import.meta.env?.BASE_URL ?? '/', globalThis.location?.href ?? 'http://localhost/')
    this.source = documentSpellingDictionaries(new URL(options.dictionaryRoot ?? 'document-spelling/', base).href, options.dictionaries)
    this.wasmModuleUrl = new URL(options.wasmModuleUrl ?? 'compute/office_compute.js', base).href
  }
  languages(): readonly string[] { return [...new Set([...this.source.values()].map(source => source.language))] }
  has(language: string): boolean { return this.source.has(language) }
  async check(language: string, words: readonly string[], signal?: AbortSignal): Promise<Uint8Array> {
    const packed = packDocumentSpellingWords(words)
    const result = await this.request(language, { type: 'check', ...packed }, signal, [packed.text.buffer, packed.offsets.buffer])
    if (result.type !== 'checked' || !(result.flags instanceof Uint8Array) || result.flags.length !== words.length || result.flags.some(flag => flag > 1)) throw new TypeError('拼写检查 Worker 返回的词标记无效。')
    return result.flags
  }
  async suggest(language: string, word: string, signal?: AbortSignal): Promise<string[]> {
    const encoded = new TextEncoder().encode(word)
    if (!encoded.length || encoded.length > MAX_DOCUMENT_SPELLING_WORD_BYTES) throw new RangeError('拼写候选词的编码长度无效。')
    const result = await this.request(language, { type: 'suggest', word: encoded }, signal, [encoded.buffer])
    if (result.type !== 'suggestions' || !Array.isArray(result.candidates) || result.candidates.length > 16 || result.candidates.some(item => typeof item !== 'string')) throw new TypeError('拼写建议无效。')
    return result.candidates
  }
  async grammar(language: string, text: string, snapshot: DocumentGrammarSnapshot, signal?: AbortSignal,
    exclusions: DocumentGrammarExclusions = EMPTY_DOCUMENT_GRAMMAR_EXCLUSIONS): Promise<DocumentGrammarResult> {
    if (!documentGrammarLanguageAvailable(language) || !text.length || text.length > DOCUMENT_GRAMMAR_MAX_UNITS) throw new RangeError('语法校对语言或片段长度无效。')
    if (!validDocumentGrammarExclusions(exclusions, text.length)) throw new TypeError('语法忽略范围无效。')
    const units = new Uint16Array(text.length)
    for (let i = 0; i < text.length; i++) units[i] = text.charCodeAt(i)
    const context = createWasmTaskControl('documentGrammar', `grammar:${this.nextId + 1}`, snapshot.unitId, snapshot.revision, DOCUMENT_GRAMMAR_BUDGET)
    const reply = await this.request(language, { type: 'grammar', text: units, context, exclusions }, signal, [units.buffer])
    if (reply.type !== 'grammar' || !matchesWasmTaskControl(reply.context, context) || !validDocumentGrammarResult(reply.result, text.length)) throw new TypeError('语法校对响应上下文无效。')
    return reply.result
  }
  dispose(): void { this.closed = true; this.stop(abortError()) }
  reset(): void { this.stop(abortError()) }

  private start(): Worker {
    if (this.worker) return this.worker
    const worker = this.options.workerFactory ? this.options.workerFactory() : new Worker(new URL('./document-spelling.worker.ts', import.meta.url), { type: 'module' })
    this.worker = worker
    worker.onmessage = ({ data }: MessageEvent<DocumentSpellingWorkerReply>) => {
      if (this.worker !== worker || !data) return
      const entry = this.pending.get(data.id)
      if (!entry) return
      if (entry.language !== data.language || data.type !== entry.type && data.type !== 'error') entry.reject(new TypeError('拼写 Worker 响应与请求不符。'))
      else if (data.type === 'error') entry.reject(new Error(data.error))
      else { this.lastMetrics = data.metrics; entry.resolve(data) }
    }
    worker.onerror = event => { if (this.worker === worker) this.stop(new Error(event.message || '拼写 Worker 无法加载。')) }
    worker.onmessageerror = () => { if (this.worker === worker) this.stop(new Error('拼写 Worker 结果无法读取。')) }
    return worker
  }
  private stop(error: unknown): void {
    this.worker?.terminate(); this.worker = undefined
    for (const entry of this.pending.values()) entry.reject(error)
    this.pending.clear()
  }
  private request(language: string, payload: Payload, signal?: AbortSignal, transfers: Transferable[] = []): Promise<DocumentSpellingWorkerReply> {
    if (this.closed || signal?.aborted) return Promise.reject(abortError(signal))
    const source = this.source.get(language)
    if (!source && payload.type !== 'grammar') return Promise.reject(new Error(`未安装校对词典：${language}`))
    const worker = this.start(), id = ++this.nextId
    return new Promise((resolve, reject) => {
      const finish = () => { this.pending.delete(id); clearTimeout(timer); signal?.removeEventListener('abort', cancel) }
      const fail = (error: unknown) => { finish(); reject(error) }
      // Harper is synchronous inside WASM. Termination interrupts it immediately and clears its text caches.
      // A queued spelling cancellation also terminates while grammar is pending, so no stale owner survives.
      const cancel = () => {
        if (payload.type === 'grammar' || [...this.pending.values()].some(entry => entry.type === 'grammar')) this.stop(abortError(signal))
        else {
          fail(abortError(signal))
          try { worker.postMessage({ type: 'cancel', id } satisfies DocumentSpellingWorkerRequest) }
          catch (error) {
            // Owner replacement may retire the transport before its pending
            // scan is aborted. Release this worker without throwing from the
            // AbortSignal listener or touching a newer transport.
            if (this.worker === worker) this.stop(error)
          }
        }
      }
      const timer = setTimeout(() => this.stop(new Error('拼写词典请求超时。')), DOCUMENT_SPELLING_TASK_TIMEOUT)
      this.pending.set(id, { language, type: payload.type === 'check' ? 'checked' : payload.type === 'grammar' ? 'grammar' : 'suggestions', resolve: data => { finish(); resolve(data) }, reject: fail })
      signal?.addEventListener('abort', cancel, { once: true })
      if (signal?.aborted) { cancel(); return }
      try {
        const job: Job = { ...payload, id, language, aff: source ? new URL(source.aff, globalThis.location?.href ?? this.wasmModuleUrl).href : '',
          dic: source ? new URL(source.dic, globalThis.location?.href ?? this.wasmModuleUrl).href : '', wasmUrl: this.wasmModuleUrl, deadline: Date.now() + DOCUMENT_SPELLING_TASK_TIMEOUT }
        worker.postMessage(job, transfers)
      } catch (error) { fail(error) }
    })
  }
}
