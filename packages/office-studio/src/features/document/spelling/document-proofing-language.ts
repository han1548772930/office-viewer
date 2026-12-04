import { DOMParser, type Element } from '@xmldom/xmldom'
import type { DocumentBlock, DocumentModel, InlineRun } from '../../../domain/model'

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main'
const LCID: Readonly<Record<string, string>> = {
  1031: 'de-DE', 1033: 'en-US', 1034: 'es-ES', 1036: 'fr-FR', 1040: 'it-IT', 1041: 'ja-JP', 1046: 'pt-BR', 1049: 'ru-RU',
  1025: 'ar-SA', 1028: 'zh-TW', 1037: 'he-IL', 1042: 'ko-KR', 2052: 'zh-CN', 2057: 'en-GB', 3082: 'es-ES', 4105: 'en-CA',
}
export interface DocumentProofingLanguage { language?: string; eastAsia?: string; bidi?: string; noProof?: boolean }
interface NativeProofing extends DocumentProofingLanguage { style?: string }
interface NativeStyle extends NativeProofing { base?: string }
function object(value: unknown): Record<string, unknown> | undefined {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined
}

export function canonicalDocumentSpellingLanguage(value: unknown): string | undefined {
  const code = typeof value === 'string' || typeof value === 'number' ? String(value).trim() : ''
  if (!code || code.length > 80) return undefined
  try { return Intl.getCanonicalLocales(LCID[code] ?? code.replaceAll('_', '-'))[0] } catch { return undefined }
}

function modelProofing(metadata?: Record<string, unknown>): DocumentProofingLanguage {
  const value = object(metadata?.documentProofing)
  const language = canonicalDocumentSpellingLanguage(value?.language)
  const eastAsia = canonicalDocumentSpellingLanguage(value?.eastAsia), bidi = canonicalDocumentSpellingLanguage(value?.bidi)
  return { ...(language ? { language } : {}), ...(eastAsia ? { eastAsia } : {}), ...(bidi ? { bidi } : {}),
    ...(typeof value?.noProof === 'boolean' ? { noProof: value.noProof } : {}) }
}

function nativeChild(parent: Element | null | undefined, name: string): Element | undefined {
  if (!parent) return undefined
  for (let node = parent.firstChild; node; node = node.nextSibling) {
    if (node.nodeType !== 1) continue
    const element = node as Element
    if (element.localName === name && wordElement(element)) return element
  }
}
function wordElement(node: Element): boolean { return node.namespaceURI === WORD || node.namespaceURI === STRICT }
function attribute(node: Element | undefined, name = 'val'): string | undefined {
  return node?.getAttributeNS(node.namespaceURI, name) ?? undefined
}
function properties(node: Element | undefined): NativeProofing {
  const lang = nativeChild(node, 'lang'), proof = nativeChild(node, 'noProof')
  const language = canonicalDocumentSpellingLanguage(attribute(lang)), eastAsia = canonicalDocumentSpellingLanguage(attribute(lang, 'eastAsia'))
  const bidi = canonicalDocumentSpellingLanguage(attribute(lang, 'bidi')), style = attribute(nativeChild(node, 'rStyle'))
  return { ...(language ? { language } : {}), ...(eastAsia ? { eastAsia } : {}), ...(bidi ? { bidi } : {}),
    ...(proof ? { noProof: !['false', '0', 'off'].includes((attribute(proof) ?? '').toLowerCase()) } : {}), ...(style ? { style } : {}) }
}
function xmlElement(xml: string): Element | null {
  if (/<!DOCTYPE/i.test(xml)) return null
  try { return new DOMParser().parseFromString(xml, 'application/xml').documentElement } catch { return null }
}
function escapeAttribute(value: string): string { return value.replaceAll('&', '&amp;').replaceAll('"', '&quot;').replaceAll('<', '&lt;') }

const formatCache = new WeakMap<object, { run: NativeProofing; paragraphStyle?: string }>()
function nativeFormat(metadata?: Record<string, unknown>): { run: NativeProofing; paragraphStyle?: string } {
  const source = object(metadata?.source), format = object(source?.sourceFormat ?? object(source?.details)?.sourceFormat)
  const recordedStyle = typeof format?.paragraphStyleId === 'string' ? format.paragraphStyleId : undefined
  if (!format || typeof format.propertiesXml !== 'string' || !/:(?:lang|noProof|pStyle|rStyle)\b|<(?:lang|noProof|pStyle|rStyle)\b/.test(format.propertiesXml)) {
    return { run: {}, paragraphStyle: recordedStyle }
  }
  let cached = formatCache.get(format)
  if (cached) return cached
  const namespaces = { w: WORD, ...object(format.namespaces) }
  const bindings = Object.entries(namespaces).flatMap(([prefix, uri]) => typeof uri === 'string' && (!prefix || /^[\w.-]+$/.test(prefix))
    ? [`xmlns${prefix ? ':' + prefix : ''}="${escapeAttribute(uri)}"`] : []).join(' ')
  const wrapper = xmlElement(`<source ${bindings}>${format.propertiesXml}</source>`)
  const paragraph = nativeChild(wrapper, 'pPr')
  cached = { run: properties(nativeChild(wrapper, 'rPr')),
    paragraphStyle: attribute(nativeChild(paragraph, 'pStyle')) ?? recordedStyle }
  formatCache.set(format, cached)
  return cached
}

interface Styles { defaults: DocumentProofingLanguage; styles: Map<string, NativeStyle>; defaultParagraph?: string }
const styleCache = new WeakMap<object, Styles>()
function documentStyles(model: Pick<DocumentModel, 'metadata'>): Styles {
  const file = object(object(object(model.metadata?.source)?.officeSource)?.styles)
  const styles: Styles = { defaults: {}, styles: new Map() }
  if (!file || typeof file.xml !== 'string') return styles
  const cached = styleCache.get(file)
  if (cached) return cached
  const root = xmlElement(file.xml)
  styles.defaults = properties(nativeChild(nativeChild(nativeChild(root, 'docDefaults'), 'rPrDefault'), 'rPr'))
  for (let node = root?.firstChild; node; node = node.nextSibling) {
    if (node.nodeType !== 1) continue
    const el = node as Element
    if (el.localName !== 'style' || !wordElement(el)) continue
    const id = attribute(el, 'styleId')
    if (!id) continue
    if (['1', 'true', 'on'].includes(attribute(el, 'default') ?? '') && attribute(el, 'type') === 'paragraph') styles.defaultParagraph ??= id
    styles.styles.set(id, { ...properties(nativeChild(el, 'rPr')), base: attribute(nativeChild(el, 'basedOn')) })
  }
  styleCache.set(file, styles)
  return styles
}
function styleProperties(styles: Styles, id?: string): DocumentProofingLanguage {
  const seen = new Set<string>(), chain: NativeStyle[] = []
  while (id && !seen.has(id) && chain.length < 128) {
    seen.add(id)
    const style = styles.styles.get(id)
    if (!style) break
    chain.push(style); id = style.base
  }
  return Object.assign({}, ...chain.reverse()) as DocumentProofingLanguage
}

export function documentProofingForParagraph(model: Pick<DocumentModel, 'metadata'>, block: DocumentBlock, fallback: string): (run: InlineRun) => DocumentProofingLanguage {
  const styles = documentStyles(model)
  const defaults = { language: fallback, ...styles.defaults, ...modelProofing(model.metadata) }
  const paragraphStyle = nativeFormat(block.metadata).paragraphStyle ?? styles.defaultParagraph
  const paragraphProofing = modelProofing(block.metadata)
  return run => {
    const direct = nativeFormat(run.metadata)
    return { ...defaults, ...styleProperties(styles, direct.paragraphStyle ?? paragraphStyle), ...paragraphProofing,
      ...styleProperties(styles, direct.run.style), ...direct.run, ...modelProofing(run.metadata) }
  }
}

export function spellingLanguageOfWord(word: string, proof: DocumentProofingLanguage): string {
  if (/[\p{Script=Han}\p{Script=Hangul}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(word)) {
    return proof.eastAsia ?? (/^(?:zh|ja|ko)(?:-|$)/i.test(proof.language ?? '') ? proof.language! : 'und')
  }
  if (/[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}]/u.test(word)) return proof.bidi ?? proof.language ?? 'und'
  return proof.language ?? 'und'
}

/** Author override stored on each selected run; retained Word source stays untouched. */
export function validatedDocumentProofingLanguage(value: DocumentProofingLanguage): DocumentProofingLanguage {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !['language', 'eastAsia', 'bidi', 'noProof'].includes(key))) throw new TypeError('校对语言设置无效。')
  const patch: DocumentProofingLanguage = {}
  for (const key of ['language', 'eastAsia', 'bidi'] as const) if (Object.hasOwn(value, key)) {
    const language = canonicalDocumentSpellingLanguage(value[key])
    if (!language) throw new TypeError('校对语言代码无效。')
    patch[key] = language
  }
  if (Object.hasOwn(value, 'noProof')) {
    if (typeof value.noProof !== 'boolean') throw new TypeError('校对开关无效。')
    patch.noProof = value.noProof
  }
  if (!Object.keys(patch).length) throw new TypeError('没有校对语言设置。')
  return patch
}

export function documentRunProofingMetadata(run: InlineRun, patch: DocumentProofingLanguage): Record<string, unknown> {
  return { ...run.metadata, documentProofing: { ...modelProofing(run.metadata), ...patch } }
}
