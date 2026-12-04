import { canonicalDocumentSpellingLanguage } from './document-proofing-language'
import type { DocumentSpellingPersonalDictionaryOptions } from './document-spelling-personal-dictionary'

export interface DocumentSpellingDictionarySource {
  language: string
  /** URLs to the original UTF-8 Hunspell affix and dictionary files. */
  aff: string
  dic: string
  /** Neutral tags may resolve to a specific installed dictionary. */
  aliases?: readonly string[]
  /** Source and distributed license for host-supplied dictionaries. */
  attribution?: string
}
export interface DocumentSpellingWorkerOptions {
  wasmModuleUrl?: string
  dictionaryRoot?: string
  /** Host dictionaries override the same built-in language; other built-ins remain available. */
  dictionaries?: readonly DocumentSpellingDictionarySource[]
  workerFactory?: () => Worker
  /** User-scoped spelling preferences for the OfficeStudio instance, outside the Worker. */
  personalDictionary?: DocumentSpellingPersonalDictionaryOptions
}

export const BUNDLED_DOCUMENT_SPELLING_LANGUAGES = Object.freeze(['en-US', 'en-GB', 'fr-FR', 'es-ES'] as const)
export function documentSpellingDictionaries(root: string, extra: readonly DocumentSpellingDictionarySource[] = []): ReadonlyMap<string, DocumentSpellingDictionarySource> {
  const directory = root.endsWith('/') ? root : `${root}/`
  const entries: DocumentSpellingDictionarySource[] = BUNDLED_DOCUMENT_SPELLING_LANGUAGES.map(language => {
    const file = language.replace('-', '_'), prefix = `${directory}${file}/${file}`
    return { language, aff: `${prefix}.aff`, dic: `${prefix}.dic`, ...(language !== 'en-GB' ? { aliases: [language.split('-')[0]!] } : {}) }
  })
  const index = new Map<string, DocumentSpellingDictionarySource>()
  for (const item of [...entries, ...extra]) {
    const language = canonicalDocumentSpellingLanguage(item.language)
    if (!language || !item.aff || !item.dic) throw new TypeError('拼写词典配置无效。')
    const entry = Object.freeze({ ...item, language })
    for (const [tag, value] of index) if (value.language === language) index.set(tag, entry)
    index.set(language, entry)
    for (const alias of item.aliases ?? []) {
      const tag = canonicalDocumentSpellingLanguage(alias)
      if (tag) index.set(tag, entry)
    }
  }
  return index
}
