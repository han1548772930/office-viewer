import { loadComputeWasm, type LoadedComputeWasm } from '../../../compute/wasm.worker'
import { isWasmRecord, isWasmTaskControl, readBoundaryCopyStats, requireIndependentOutput } from '../../../platform/wasm/task-protocol'
import { MAX_DOCUMENT_SPELLING_BATCH_WORDS, MAX_DOCUMENT_SPELLING_WORD_BYTES, type DocumentSpellingWorkerRequest, type DocumentSpellingWorkerReply } from './document-spelling-protocol'
import { DOCUMENT_GRAMMAR_BUDGET, DOCUMENT_GRAMMAR_MAX_UNITS, documentGrammarLanguageAvailable, readDocumentGrammarReply, validDocumentGrammarExclusions } from './document-grammar-protocol'

type Job = Exclude<DocumentSpellingWorkerRequest, { type: 'cancel' }>
interface Dictionary {
  check_batch(text: Uint8Array, offsets: Uint32Array): unknown
  suggest(word: Uint8Array): unknown
  transfer_stats(): unknown
  free(): void
}
interface Grammar { check(text: Uint16Array, control: unknown): unknown; transfer_stats(): unknown; free(): void }
const scope = self as unknown as Pick<DedicatedWorkerGlobalScope, 'onmessage' | 'postMessage'>
const dictionaries = new Map<string, Dictionary>()
const pending = new Map<number, AbortController>()
let compute: Promise<LoadedComputeWasm> | undefined, moduleUrl = '', serial = Promise.resolve()
let grammar: Grammar | undefined, grammarLanguage = ''

/** Cap each stream regardless of a missing Content-Length or transfer encoding. */
async function dictionaryAsset(url: string, maximum: number, signal: AbortSignal): Promise<Uint8Array> {
  const response = await fetch(url, { signal, credentials: 'same-origin' })
  if (!response.ok || !response.body) throw new Error(`词典文件读取失败 (${response.status})。`)
  const hint = Number(response.headers.get('Content-Length'))
  if (hint > maximum) { await response.body.cancel(); throw new RangeError('词典文件超出支持大小。') }
  const reader = response.body.getReader(), chunks: Uint8Array[] = []
  try {
    let length = 0
    for (;;) {
      const { value, done } = await reader.read()
      if (done) break
      length += value.byteLength
      if (length > maximum) { await reader.cancel(); throw new RangeError('词典文件超出支持大小。') }
      chunks.push(value)
    }
    if (!length) throw new RangeError('词典文件没有内容。')
    const bytes = new Uint8Array(length)
    let start = 0
    for (const chunk of chunks) { bytes.set(chunk, start); start += chunk.byteLength }
    return bytes
  } finally { reader.releaseLock() }
}
function dictionaryOwner(value: unknown): value is Dictionary {
  return isWasmRecord(value) && ['check_batch', 'suggest', 'transfer_stats', 'free'].every(key => typeof value[key] === 'function')
}
async function getCompute(job: Job): Promise<LoadedComputeWasm> {
  if (moduleUrl && moduleUrl !== job.wasmUrl) throw new Error('拼写计算模块在会话中不可更改。')
  moduleUrl = job.wasmUrl
  return compute ??= loadComputeWasm(moduleUrl).catch(error => { compute = undefined; throw error })
}
async function getDictionary(job: Job, signal: AbortSignal): Promise<{ dictionary: Dictionary; memory: WebAssembly.Memory; yieldWorker: () => Promise<unknown> }> {
  const loaded = await getCompute(job)
  const key = JSON.stringify([job.language, job.aff, job.dic])
  let dictionary = dictionaries.get(key)
  if (!dictionary) {
    const create: unknown = Reflect.get(loaded.module, 'create_document_spelling_dictionary')
    if (typeof create !== 'function') throw new Error('Rust 计算模块缺少拼写词典接口。')
    const [aff, dic] = await Promise.all([dictionaryAsset(job.aff, 2 * 1024 * 1024, signal), dictionaryAsset(job.dic, 16 * 1024 * 1024, signal)])
    signal.throwIfAborted()
    const value: unknown = create(aff, dic)
    if (!dictionaryOwner(value)) throw new Error('拼写词典所有权接口无效。')
    dictionary = value
  }
  dictionaries.delete(key); dictionaries.set(key, dictionary)
  if (dictionaries.size > 3) {
    const oldest = dictionaries.keys().next().value!
    dictionaries.get(oldest)?.free(); dictionaries.delete(oldest)
  }
  return { dictionary, memory: loaded.memory, yieldWorker: () => loaded.module.compute_yield() }
}
function checkJob(job: Job): void {
  if (!Number.isSafeInteger(job.id) || !Number.isFinite(job.deadline) || !job.language || !job.wasmUrl
    || job.type !== 'grammar' && (!job.aff || !job.dic)) throw new TypeError('拼写 Worker 请求无效。')
  if (job.type === 'grammar') {
    if (!(job.text instanceof Uint16Array) || !job.text.length || job.text.length > DOCUMENT_GRAMMAR_MAX_UNITS
      || !documentGrammarLanguageAvailable(job.language) || !validDocumentGrammarExclusions(job.exclusions, job.text.length)
      || !isWasmTaskControl(job.context) || job.context.kind !== 'documentGrammar'
      || job.context.requestId !== `grammar:${job.id}` || job.context.budget.maxInputBytes !== DOCUMENT_GRAMMAR_BUDGET.maxInputBytes
      || job.context.budget.maxOutputBytes !== DOCUMENT_GRAMMAR_BUDGET.maxOutputBytes
      || job.context.budget.maxWorkingBytes !== DOCUMENT_GRAMMAR_BUDGET.maxWorkingBytes) throw new TypeError('语法 Worker 请求无效。')
  } else if (job.type === 'check') {
    if (!(job.text instanceof Uint8Array) || !(job.offsets instanceof Uint32Array) || job.offsets.length < 2
      || job.offsets.length > MAX_DOCUMENT_SPELLING_BATCH_WORDS + 1
      || job.text.byteLength > MAX_DOCUMENT_SPELLING_BATCH_WORDS * MAX_DOCUMENT_SPELLING_WORD_BYTES) throw new RangeError('拼写 Worker 批次无效。')
  } else if (job.type !== 'suggest' || !(job.word instanceof Uint8Array) || !job.word.length || job.word.length > MAX_DOCUMENT_SPELLING_WORD_BYTES) throw new TypeError('拼写候选请求无效。')
}
function reply(result: DocumentSpellingWorkerReply, transfer: Transferable[] = []): void { scope.postMessage(result, transfer) }
async function perform(job: Job, controller: AbortController): Promise<void> {
  const { signal } = controller
  const current = () => { signal.throwIfAborted(); if (Date.now() > job.deadline) throw new Error('拼写 Worker 请求超时。') }
  try {
    checkJob(job); current()
    if (job.type === 'grammar') {
      const loaded = await getCompute(job)
      await loaded.module.compute_yield(); current()
      if (grammarLanguage !== job.language) { grammar?.free(); grammar = undefined; grammarLanguage = '' }
      if (!grammar) {
        const value = loaded.module.create_document_grammar(job.language)
        if (!isWasmRecord(value) || !['check', 'transfer_stats', 'free'].every(key => typeof value[key] === 'function')) throw new TypeError('语法规则所有权接口无效。')
        grammar = value as unknown as Grammar; grammarLanguage = job.language
      }
      // This call cannot yield inside Harper. Client cancellation terminates the Worker.
      const result = readDocumentGrammarReply(grammar.check(job.text, { context: job.context, exclusions: job.exclusions }), job.context, job.text.length)
      const metrics = { inputBytes: job.text.byteLength, outputBytes: 0, structuredResultMessages: 1,
        dictionaryBoundary: readBoundaryCopyStats(grammar.transfer_stats()) }
      await loaded.module.compute_yield(); current()
      reply({ type: 'grammar', id: job.id, language: job.language, context: job.context, result, metrics })
      return
    }
    const { dictionary, memory, yieldWorker } = await getDictionary(job, signal)
    await yieldWorker(); current()
    if (job.type === 'check') {
      const flags = dictionary.check_batch(job.text, job.offsets)
      if (!(flags instanceof Uint8Array) || flags.length !== job.offsets.length - 1) throw new TypeError('拼写检查结果无效。')
      const buffer = requireIndependentOutput(flags, memory)
      const metrics = { inputBytes: job.text.buffer.byteLength + job.offsets.buffer.byteLength, outputBytes: flags.byteLength, structuredResultMessages: 0,
        dictionaryBoundary: readBoundaryCopyStats(dictionary.transfer_stats()) }
      current(); reply({ type: 'checked', id: job.id, language: job.language, flags: flags as Uint8Array<ArrayBuffer>, metrics }, [buffer])
    } else {
      const candidates = dictionary.suggest(job.word)
      if (!Array.isArray(candidates) || candidates.length > 16 || candidates.some(value => typeof value !== 'string')) throw new TypeError('拼写候选结果无效。')
      const metrics = { inputBytes: job.word.byteLength, outputBytes: 0, structuredResultMessages: 1, dictionaryBoundary: readBoundaryCopyStats(dictionary.transfer_stats()) }
      current(); reply({ type: 'suggestions', id: job.id, language: job.language, candidates, metrics })
    }
  } catch (error) {
    if (job.type === 'grammar') { grammar?.free(); grammar = undefined; grammarLanguage = '' }
    if (!signal.aborted) reply({ type: 'error', id: job.id, language: job.language,
      error: error instanceof Error ? error.message : isWasmRecord(error) && typeof error.message === 'string' ? error.message : '词典服务无法完成请求。' })
    controller.abort()
  } finally { pending.delete(job.id) }
}

scope.onmessage = ({ data }: MessageEvent<DocumentSpellingWorkerRequest>) => {
  if (!data || !Number.isSafeInteger(data.id)) return
  if (data.type === 'cancel') { pending.get(data.id)?.abort(); return }
  if (pending.has(data.id)) return
  const controller = new AbortController()
  pending.set(data.id, controller)
  serial = serial.then(() => perform(data, controller))
}
