import type { DocumentCharacterLocale, DocumentEmojiLocaleData } from '../model/document-character-catalog'

type LocaleResponse = Pick<Response, 'ok' | 'status' | 'json'>
type LocaleFetch = (url: string) => Promise<LocaleResponse>

function stringRecord(value: unknown): value is Record<string, string> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
    && Object.values(value).every(entry => typeof entry === 'string')
}

/** Failed asset requests are released so the same open picker can retry. */
export function createDocumentEmojiLocaleLoader(urls: Readonly<Record<string, string>>, fetchLocale: LocaleFetch) {
  const pendingByLocale = new Map<DocumentCharacterLocale, Promise<DocumentEmojiLocaleData>>()
  return (locale: DocumentCharacterLocale): Promise<DocumentEmojiLocaleData> => {
    const existing = pendingByLocale.get(locale)
    if (existing) return existing
    const url = urls[`../model/emoji-locales/${locale}.generated.json`]
    if (!url) return Promise.reject(new RangeError(`Unknown document emoji locale ${locale}`))
    const pending = Promise.resolve().then(() => fetchLocale(url)).then(async response => {
      if (!response.ok) throw new Error(`Document emoji locale request failed (${response.status})`)
      const data: unknown = await response.json()
      if (typeof data !== 'object' || data === null || !('locale' in data) || data.locale !== locale
        || !('emojiTitles' in data) || !stringRecord(data.emojiTitles)
        || !('emojiSearchIndex' in data) || !stringRecord(data.emojiSearchIndex)) {
        throw new TypeError('Document emoji locale asset has invalid data or a mismatched locale')
      }
      return { locale, emojiTitles: data.emojiTitles, emojiSearchIndex: data.emojiSearchIndex }
    }).catch(error => { pendingByLocale.delete(locale); throw error })
    pendingByLocale.set(locale, pending)
    return pending
  }
}
