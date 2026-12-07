import { canonicalDocumentSpellingLanguage } from './document-proofing-language'
import { documentSpellingDictionaryKey, validDocumentSpellingToken, type DocumentSpellingWord } from './document-spelling-model'

export const DOCUMENT_SPELLING_ALL_LANGUAGES = '*'
export const MAX_DOCUMENT_SPELLING_DICTIONARY_IMPORT_BYTES = 256 * 1024
const MAX_ENTRIES = 5_000
const MAX_SNAPSHOT_LENGTH = 512 * 1024
const STORAGE_KEY = 'office-studio.document.spelling-personal.v1'

export interface DocumentSpellingPersonalEntry { readonly word: string; readonly language: string }
export interface DocumentSpellingPersonalDictionaryOptions {
  /** Keep this stable across sessions. The default is shared by the same user on this origin. */
  namespace?: string
  /** Synchronous per-instance preferences adapter; defaults to browser localStorage. */
  storage?: Pick<Storage, 'getItem' | 'setItem'>
}
export interface DocumentSpellingPersonalDictionaryView {
  readonly entries: readonly DocumentSpellingPersonalEntry[]
  readonly available: boolean
  readonly error?: string
}
export interface DocumentSpellingPersonalLexicon {
  readonly view: DocumentSpellingPersonalDictionaryView
  has(word: Pick<DocumentSpellingWord, 'language' | 'key'>): boolean
}
export const EMPTY_DOCUMENT_SPELLING_PERSONAL_DICTIONARY: DocumentSpellingPersonalDictionaryView = Object.freeze({ entries: Object.freeze([]), available: false })

function personalLanguage(language: unknown): string {
  const result = language === DOCUMENT_SPELLING_ALL_LANGUAGES ? language : canonicalDocumentSpellingLanguage(language)
  if (!result || result === 'und') throw new TypeError('个人词典语言无效。')
  return result
}
function normalizeEntry(entry: unknown): DocumentSpellingPersonalEntry {
  if (!entry || typeof entry !== 'object' || !('word' in entry) || !('language' in entry) || typeof entry.word !== 'string'
    || entry.word.length > 160) throw new TypeError('个人词典每项必须是一个单词。')
  const word = entry.word.trim().normalize('NFC')
  if (!validDocumentSpellingToken(word)) throw new TypeError('个人词典每项必须是一个单词。')
  return Object.freeze({ word, language: personalLanguage(entry.language) })
}
function entryKey(entry: DocumentSpellingPersonalEntry): string {
  return documentSpellingDictionaryKey({ key: entry.word, language: entry.language })
}
function lexicon(entries: ReadonlyMap<string, DocumentSpellingPersonalEntry>, available: boolean, error?: string): DocumentSpellingPersonalLexicon {
  return { view: Object.freeze({ entries: Object.freeze([...entries.values()]), available, ...(error ? { error } : {}) }),
    has: ({ language, key }) => entries.size > 0 && (entries.has(documentSpellingDictionaryKey({ language, key }))
      || entries.has(documentSpellingDictionaryKey({ language: DOCUMENT_SPELLING_ALL_LANGUAGES, key }))) }
}

export function decodeDocumentSpellingDictionaryFile(buffer: ArrayBuffer): string {
  if (buffer.byteLength > MAX_DOCUMENT_SPELLING_DICTIONARY_IMPORT_BYTES) throw new RangeError('导入文件超过 256 KiB。')
  const bytes = new Uint8Array(buffer)
  const label = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
    : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8'
  try { return new TextDecoder(label, { fatal: true }).decode(bytes) }
  catch { throw new TypeError('词典必须是 UTF-8 或带 BOM 的 UTF-16 文本。') }
}

/** Plain one-word lines, or a word-only .dic with an optional entry count. Reject affix flags and morphology. */
export function parseDocumentSpellingDictionaryImport(text: string, language: string): readonly DocumentSpellingPersonalEntry[] {
  if (typeof text !== 'string' || text.length > MAX_DOCUMENT_SPELLING_DICTIONARY_IMPORT_BYTES
    || new TextEncoder().encode(text).byteLength > MAX_DOCUMENT_SPELLING_DICTIONARY_IMPORT_BYTES) throw new RangeError('导入文本超过 256 KiB。')
  const targetLanguage = personalLanguage(language)
  const rows = text.replace(/^\uFEFF/u, '').split(/\r\n|[\r\n]/u)
  const words = rows.flatMap((line, index) => line.trim() ? [{ line, index }] : [])
  const header = words[0]?.line.trim(), count = header && /^\d+$/u.test(header) ? Number(header) : undefined
  if (count !== undefined) {
    if (count !== words.length - 1) throw new TypeError('词典首行词条数与文件内容不符。')
    words.shift()
  }
  if (words.length > MAX_ENTRIES) throw new RangeError('每份个人词典最多 5,000 个词条。')
  if (!words.length) throw new TypeError('文件没有可导入的词条。')
  const entries = new Map<string, DocumentSpellingPersonalEntry>()
  for (const { line, index } of words) {
    let entry: DocumentSpellingPersonalEntry
    try { entry = normalizeEntry({ word: line, language: targetLanguage }) }
    catch { throw new TypeError(`第 ${index + 1} 行无效；每行只允许一个词，不含词缀标记。`) }
    entries.set(entryKey(entry), entry)
  }
  return [...entries.values()]
}

interface LoadedDictionary { key: string; raw: string | null; value: DocumentSpellingPersonalLexicon }

/**
 * ONLYOFFICE web-apps f79972a, DocumentHolderExt.onToDictionary, calls a
 * different command from Ignore All. The fixed 9.4 SDK (99dbe25, word/sdk-all-min.js)
 * forwards the literal word, without a locale, to the desktop host's SpellCheck/add.
 * Web persistence, individual deletion, and import below are local implementations.
 * Personal entries overlay the built-in lexicon; they never enter the Worker or DOCX.
 */
export class DocumentSpellingPersonalDictionary {
  private loaded?: LoadedDictionary
  private readonly namespace: string

  private readonly options: DocumentSpellingPersonalDictionaryOptions
  constructor(options: DocumentSpellingPersonalDictionaryOptions = {}) {
    this.options = options

    const namespace = options.namespace ?? 'default'
    if (typeof namespace !== 'string' || !namespace.trim() || namespace.length > 120) throw new TypeError('个人词典存储命名空间无效。')
    this.namespace = namespace
  }

  private key(userId: string): string { return `${STORAGE_KEY}:${JSON.stringify([this.namespace, userId])}` }
  private storage(): DocumentSpellingPersonalDictionaryOptions['storage'] {
    return this.options.storage ?? (typeof window !== 'undefined' ? window.localStorage : undefined)
  }
  clearCachedSnapshot(): void { this.loaded = undefined }
  snapshot(userId: string, reload = false): DocumentSpellingPersonalLexicon {
    const key = this.key(userId)
    if (!reload && this.loaded?.key === key) return this.loaded.value
    try { return this.load(key, this.storage()) }
    catch (error) {
      if (this.loaded?.key === key) this.loaded = undefined
      return lexicon(new Map(), false, error instanceof Error ? error.message : '无法读取个人词典。')
    }
  }
  add(userId: string, value: DocumentSpellingPersonalEntry): boolean {
    const entry = normalizeEntry(value)
    return this.update(userId, items => {
      const key = entryKey(entry)
      if (items.has(key)) return 0
      items.set(key, entry); return 1
    }) > 0
  }
  remove(userId: string, value: DocumentSpellingPersonalEntry): boolean {
    const key = entryKey(normalizeEntry(value))
    return this.update(userId, items => Number(items.delete(key))) > 0
  }
  import(userId: string, text: string, language: string): number {
    const entries = parseDocumentSpellingDictionaryImport(text, language)
    return this.update(userId, items => {
      const previous = items.size
      for (const entry of entries) items.set(entryKey(entry), entry)
      return items.size - previous
    })
  }

  private load(key: string, storage: DocumentSpellingPersonalDictionaryOptions['storage']): DocumentSpellingPersonalLexicon {
    if (!storage) return lexicon(new Map(), false, '没有可用的个人词典存储。')
    const raw = storage.getItem(key)
    if (this.loaded?.key === key && this.loaded.raw === raw) return this.loaded.value
    const entries = new Map<string, DocumentSpellingPersonalEntry>()
    if (raw !== null) {
      if (raw.length > MAX_SNAPSHOT_LENGTH) throw new RangeError('保存的个人词典超过大小限制。')
      const data: unknown = JSON.parse(raw)
      if (!data || typeof data !== 'object' || !('version' in data) || data.version !== 1
        || !('entries' in data) || !Array.isArray(data.entries) || data.entries.length > MAX_ENTRIES) throw new TypeError('保存的个人词典格式无效。')
      for (const value of data.entries) {
        const entry = normalizeEntry(value)
        entries.set(entryKey(entry), entry)
      }
    }
    const value = lexicon(entries, true)
    this.loaded = { key, raw, value }
    return value
  }
  private update(userId: string, mutate: (entries: Map<string, DocumentSpellingPersonalEntry>) => number): number {
    const key = this.key(userId), storage = this.storage()
    if (!storage) throw new Error('没有可用的个人词典存储。')
    // Reload before each mutation so separately created instances do not overwrite an earlier save.
    const previous = this.load(key, storage)
    const entries = new Map(previous.view.entries.map(entry => [entryKey(entry), entry]))
    const changed = mutate(entries)
    if (!changed) return 0
    if (entries.size > MAX_ENTRIES) throw new RangeError('每份个人词典最多 5,000 个词条。')
    const raw = JSON.stringify({ version: 1, entries: [...entries.values()] })
    if (raw.length > MAX_SNAPSHOT_LENGTH) throw new RangeError('个人词典超过存储空间限制。')
    storage.setItem(key, raw) // No in-memory change is published before persistence succeeds.
    this.loaded = { key, raw, value: lexicon(entries, true) }
    return changed
  }
}
