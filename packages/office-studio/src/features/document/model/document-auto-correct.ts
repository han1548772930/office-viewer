import type { DocumentModel } from '../../../domain/model'

export interface DocumentAutoCorrectSettings {
  version: 1
  locale: string
  smartQuotes: boolean
  hyphens: boolean
  doubleSpacePeriod: boolean
  capitalizeSentences: boolean
  /** Defaults to enabled for version 1 snapshots that predate this option. */
  autoHyperlinks?: boolean
  replacements: Array<{ from: string; to: string }>
  sentenceExceptions: string[]
}

const booleanSettings = ['smartQuotes', 'hyphens', 'doubleSpacePeriod', 'capitalizeSentences'] as const
const word = /^[\p{L}\p{N}][\p{L}\p{M}\p{N}'’\u2010-]*$/u
const unsafeText = /[\u0000-\u001f\u007f\u2028\u2029\uD800-\uDFFF\uFFFC]/u

export function normalizeDocumentAutoCorrectSettings(input: unknown): DocumentAutoCorrectSettings {
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('自动更正设置无效。')
  const settings = input as Record<string, unknown>
  if (settings.version !== 1 || typeof settings.locale !== 'string' || !settings.locale || settings.locale.length > 48
    || booleanSettings.some(key => typeof settings[key] !== 'boolean')
    || settings.autoHyperlinks !== undefined && typeof settings.autoHyperlinks !== 'boolean' || !Array.isArray(settings.replacements)
    || settings.replacements.length > 512 || !Array.isArray(settings.sentenceExceptions) || settings.sentenceExceptions.length > 128) {
    throw new TypeError('自动更正设置无效或超出预算。')
  }
  const locale = Intl.getCanonicalLocales(settings.locale)[0]!
  if (!locale) throw new RangeError('自动更正语言无效。')
  const fold = (text: string) => text.normalize('NFC').toLocaleLowerCase(locale)
  const seen = new Set<string>()
  const replacements = settings.replacements.map((entry: unknown) => {
    if (!entry || typeof entry !== 'object') throw new TypeError('自动更正词条无效。')
    const { from, to } = entry as Record<string, unknown>
    if (typeof from !== 'string' || from.length > 64 || !word.test(from) || typeof to !== 'string'
      || !to.trim() || to.length > 256 || unsafeText.test(to) || seen.has(fold(from))) {
      throw new TypeError('自动更正词条无效或重复。')
    }
    seen.add(fold(from))
    return { from, to }
  })
  const sentenceExceptions = new Set<string>()
  for (const value of settings.sentenceExceptions as unknown[]) {
    if (typeof value !== 'string' || value.length > 64 || !/^(?:\p{L}[\p{L}\p{M}]*\.)+$/u.test(value)) {
      throw new TypeError('句首大写例外应为以句点结尾的缩写。')
    }
    sentenceExceptions.add(fold(value))
  }
  return { version: 1, locale, smartQuotes: settings.smartQuotes as boolean, hyphens: settings.hyphens as boolean,
    doubleSpacePeriod: settings.doubleSpacePeriod as boolean, capitalizeSentences: settings.capitalizeSentences as boolean,
    autoHyperlinks: settings.autoHyperlinks !== false, replacements, sentenceExceptions: [...sentenceExceptions] }
}

export function documentAutoCorrectSettings(model: Pick<DocumentModel, 'metadata'>): DocumentAutoCorrectSettings {
  const stored = model.metadata?.documentAutoCorrect
  // web-apps f79972a, Document Editor Main.js:3345-3387 (desktop defaults outside macOS).
  return stored === undefined ? { version: 1, locale: 'en-US', smartQuotes: true, hyphens: true, doubleSpacePeriod: false,
    capitalizeSentences: true, autoHyperlinks: true, replacements: [], sentenceExceptions: ['dr.', 'e.g.', 'i.e.', 'mr.', 'mrs.', 'ms.', 'prof.', 'vs.'] }
    : normalizeDocumentAutoCorrectSettings(stored)
}

export function setDocumentAutoCorrectSettings(model: DocumentModel, input: unknown): void {
  model.metadata = { ...model.metadata, documentAutoCorrect: normalizeDocumentAutoCorrectSettings(input) }
}

interface Correction { start: number; end?: number; text: string }

/** ONLYOFFICE web-apps f79972a, AutoCorrectDialog.js:279–329,437–446:
 * quotes, double hyphen, double space, and locale-specific sentence exceptions.
 * Only the short, live typing suffix is examined. Office text and paste stay literal. */
export function planDocumentAutoCorrection(text: string, offset: number, input: string, settings: DocumentAutoCorrectSettings): Correction | undefined {
  if (offset < 0 || offset > text.length || [...input].length !== 1) return
  const prefix = text.slice(Math.max(0, offset - 512), offset)
  if (settings.smartQuotes && (input === '"' || input === "'")) {
    const apostrophe = input === "'"
    const opening = !prefix || /[\s([\{\u2013\u2014]$/u.test(prefix)
    const language = settings.locale.split('-')[0]
    if (language === 'de' && apostrophe && !opening && /\p{L}$/u.test(prefix) && /^\p{L}/u.test(text.slice(offset))) return { start: offset, text: '’' }
    // SDK word bundle 99dbe25, sdk-all.js:8282 (fZj) uses nonbreaking
    // spaces inside French guillemets and no such spaces for Russian.
    if (language === 'fr' && !apostrophe) return { start: offset, text: opening ? '«\u00a0' : '\u00a0»' }
    const pair = language === 'de' ? (apostrophe ? '‚‘' : '„“') : language === 'ru' && !apostrophe ? '«»' : apostrophe ? '‘’' : '“”'
    return { start: offset, text: pair[opening ? 0 : 1]! }
  }
  if (settings.hyphens && input === '-' && prefix.endsWith('-')) {
    return { start: offset - 1, text: '—' }
  }
  if (settings.hyphens && input === ' ' && /[\p{L}\p{N}] -$/u.test(prefix)) {
    return { start: offset - 1, text: '– ' }
  }
  if (settings.doubleSpacePeriod && input === ' ' && /[\p{L}\p{N})\]”’] $/u.test(prefix) && !/^\s/u.test(text.slice(offset))) {
    return { start: offset - 1, text: '. ' }
  }
  if (settings.replacements.length && /[\n .,!?;:，。！？；：]/u.test(input)) {
    const token = /(?:^|\s)([\p{L}\p{N}][\p{L}\p{M}\p{N}'’\u2010-]{0,63})$/u.exec(prefix)?.[1]
    const replacement = token && settings.replacements.find(item => item.from.normalize('NFC').toLocaleLowerCase(settings.locale)
      === token.normalize('NFC').toLocaleLowerCase(settings.locale))
    if (token && replacement && replacement.to !== token) return { start: offset - token.length, text: replacement.to + input }
  }
  // SDK word bundle 99dbe25, sdk-all.js:8285 (PYj): capitalize a
  // completed lowercase word, after checking the previous sentence boundary.
  if (settings.capitalizeSentences && /^[\n .,!?;:，。！？；：]$/u.test(input) && !/^[\p{L}\p{M}\p{N}]/u.test(text.slice(offset))) {
    const token = /(?:^|\s)(\p{Ll}[\p{Ll}\p{M}]*)$/u.exec(prefix)?.[1]
    if (!token || /^(?:www|https?)$/u.test(token)) return
    const leading = prefix.slice(0, -token.length)
    const atStart = offset === prefix.length && !leading.trim() || /[.!?。！？]\s+$/u.test(leading)
    const abbreviation = /(?:^|\s)((?:\p{L}[\p{L}\p{M}]*\.)+)\s+$/u.exec(leading)?.[1]?.toLocaleLowerCase(settings.locale)
    if (atStart && (!abbreviation || !/^(?:\p{L}\.)+$/u.test(abbreviation) && !settings.sentenceExceptions.includes(abbreviation))) {
      const start = offset - token.length
      const first = /^\p{Ll}\p{M}*/u.exec(token)![0]
      const upper = first.toLocaleUpperCase(settings.locale)
      if (upper !== first) return { start, end: start + first.length, text: upper }
    }
  }
}

/** ONLYOFFICE 99dbe25 SDK word bundle, sdk-all.js:8284 (SYj): link a
 * completed address; use the editor's existing HTTP(S) and mailto policy. */
export function planDocumentAutoHyperlink(text: string, offset: number, input: string): { start: number; end: number; target: string } | undefined {
  if (input !== ' ' && input !== '\n' || offset <= 0 || offset > text.length || /^\S/u.test(text.slice(offset))) return
  const from = Math.max(0, offset - 2048)
  const prefix = text.slice(from, offset)
  const token = /\S+$/u.exec(prefix)
  if (!token || token.index === 0 && from && !/\s/u.test(text[from - 1]!)) return
  const opening = /^[([{<"'“‘«]+/u.exec(token[0])?.[0].length ?? 0
  let address = token[0].slice(opening).replace(/[.,;:!?"'”’»>]+$/u, '')
  for (const [open, close] of [['(', ')'], ['[', ']'], ['{', '}']] as const) {
    let excess = address.split(close).length - address.split(open).length
    while (excess-- > 0 && address.endsWith(close)) address = address.slice(0, -1)
  }
  if (/[\\<>\u0000-\u0020\u007f\u2028\u2029\uD800-\uDFFF\uFFFC]/u.test(address)) return
  const email = /^(?:mailto:)?[\p{L}\p{N}._%+-]+@(?:[\p{L}\p{N}](?:[\p{L}\p{N}-]*[\p{L}\p{N}])?\.)+[\p{L}]{2,}$/iu.test(address)
  const target = email ? (/^mailto:/iu.test(address) ? address : `mailto:${address}`)
    : /^www\.[^./]/iu.test(address) ? `https://${address}` : /^https?:\/\//iu.test(address) ? address : undefined
  if (!target) return
  try {
    const url = new URL(target)
    if (!email && (!url.hostname || url.username || url.password || !url.hostname.includes('.') && !url.hostname.startsWith('['))) return
  } catch { return }
  const start = from + token.index + opening
  return { start, end: start + address.length, target }
}
