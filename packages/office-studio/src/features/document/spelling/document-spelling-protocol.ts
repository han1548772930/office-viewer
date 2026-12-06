import type { BoundaryCopyStats, WasmTaskControl } from '../../../platform/wasm/task-protocol'
import type { DocumentGrammarExclusions, DocumentGrammarResult } from './document-grammar-protocol'

export const MAX_DOCUMENT_SPELLING_BATCH_WORDS = 512
export const MAX_DOCUMENT_SPELLING_WORD_BYTES = 256
export const DOCUMENT_SPELLING_TASK_TIMEOUT = 20_000
export interface PackedDocumentSpellingWords { text: Uint8Array<ArrayBuffer>; offsets: Uint32Array<ArrayBuffer> }
interface Request { id: number; language: string; aff: string; dic: string; wasmUrl: string; deadline: number }
export type DocumentSpellingWorkerRequest = (Request & ({ type: 'check' } & PackedDocumentSpellingWords | { type: 'suggest'; word: Uint8Array<ArrayBuffer> }
  | { type: 'grammar'; text: Uint16Array<ArrayBuffer>; context: WasmTaskControl; exclusions: DocumentGrammarExclusions })) | { type: 'cancel'; id: number }
export interface DocumentSpellingWorkerMetrics {
  /** Payload bytes transferred across threads; no JS/WASM memory aliasing. */
  inputBytes: number; outputBytes: number; structuredResultMessages: number
  /** Cumulative JS↔WASM copies for the currently selected dictionary owner. */
  dictionaryBoundary: BoundaryCopyStats
}
export type DocumentSpellingWorkerReply = { id: number; language: string } & (
  { type: 'checked'; flags: Uint8Array<ArrayBuffer>; metrics: DocumentSpellingWorkerMetrics }
  | { type: 'grammar'; result: DocumentGrammarResult; context: WasmTaskControl; metrics: DocumentSpellingWorkerMetrics }
  | { type: 'suggestions'; candidates: string[]; metrics: DocumentSpellingWorkerMetrics }
  | { type: 'error'; error: string })

export function packDocumentSpellingWords(words: readonly string[]): PackedDocumentSpellingWords {
  if (!words.length || words.length > MAX_DOCUMENT_SPELLING_BATCH_WORDS || words.some(word => !word || word.length > MAX_DOCUMENT_SPELLING_WORD_BYTES)) throw new RangeError('拼写批次长度无效。')
  const encoder = new TextEncoder()
  const text = new Uint8Array(words.reduce((total, word) => total + word.length * 3, 0)), offsets = new Uint32Array(words.length + 1)
  let length = 0
  for (const [index, word] of words.entries()) {
    const result = encoder.encodeInto(word, text.subarray(length))
    if (result.read !== word.length || !result.written || result.written > MAX_DOCUMENT_SPELLING_WORD_BYTES) throw new RangeError('拼写单词编码长度无效。')
    length += result.written; offsets[index + 1] = length
  }
  return { text: text.subarray(0, length), offsets }
}
