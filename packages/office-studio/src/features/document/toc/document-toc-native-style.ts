import type { DocumentBlock, DocumentDefaultStyle, DocumentModel, DocumentParagraphStyle } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentDefaultStyle } from '../model/document-default-style'
import { resolveDocumentNativeParagraphStyle } from '../model/document-native-paragraph-style'
import type { DocumentTocOptions } from './document-toc'

const record = (value: unknown): Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const normalizedName = (value: string): string => value.replace(/\s+/g, '').toLowerCase()

/** These definitions contain the Rust parser's resolved inheritance. */
export function documentNativeParagraphStyleDefinitions(model: DocumentModel): Record<string, unknown>[] {
  const source = record(model.metadata?.source), styles = source.paragraphStyles ?? record(source.metadata).paragraphStyles
  return (Array.isArray(styles) ? styles : []).flatMap(value => {
    const style = record(value)
    return typeof style.id === 'string' && style.id.length > 0 && style.id.length <= 256 ? [style] : []
  })
}

function styleName(style: Record<string, unknown>): string {
  return normalizedName(typeof style.name === 'string' ? style.name : String(style.id ?? ''))
}

function paragraphStyleId(block: DocumentBlock | undefined): string | undefined {
  if (!block) return undefined
  const details = record(record(block.metadata.source).details), native = record(details.style), format = record(details.sourceFormat)
  const id = details.styleId ?? native.styleId ?? format.paragraphStyleId ?? block.metadata.paragraphStyleId
  return typeof id === 'string' && id.length > 0 && id.length <= 256 ? id : undefined
}

function paragraphStyleName(block: DocumentBlock | undefined, styles: readonly Record<string, unknown>[]): string {
  const id = paragraphStyleId(block)
  if (!id) return ''
  const name = normalizedName(id)
  if (/^toc(?:[1-9]|heading)$/.test(name)) return name
  const style = styles.find(style => style.id === id)
  return style ? styleName(style) : name
}

function textStyle(style: Record<string, unknown>, defaults: DocumentDefaultStyle['text']): DocumentDefaultStyle['text'] {
  const native = record(style.runStyle), result = { ...defaults }
  for (const key of ['bold', 'italic', 'underline', 'strike'] as const) if (typeof native[key] === 'boolean') result[key] = native[key]
  const font = native.resolvedFontFamilyAscii ?? native.fontFamilyAscii ?? native.resolvedFontFamilyHAnsi ?? native.fontFamilyHAnsi ?? native.fontFamily
  const asian = native.resolvedFontFamilyEastAsia ?? native.fontFamilyEastAsia
  if (typeof font === 'string' && font.trim()) result.fontFamily = font
  if (typeof asian === 'string' && asian.trim()) result.eastAsiaFontFamily = asian
  if (typeof native.fontSizePt === 'number' && Number.isFinite(native.fontSizePt) && native.fontSizePt > 0) result.fontSize = native.fontSizePt
  if (typeof native.color === 'string' && /^(?:auto|#?[\da-f]{6})$/i.test(native.color)) result.color = native.color.toLowerCase() === 'auto' ? 'auto' : native.color.startsWith('#') ? native.color : `#${native.color.toUpperCase()}`
  return result
}

export interface DocumentNativeTocEntryFormat {
  styleId: string
  style: DocumentParagraphStyle
  text: DocumentDefaultStyle['text']
  nativeStyle: Record<string, unknown>
}

/** Fixed copyTocParagraph selects a matching target/level template and a
 * canonical TOC style, then drops direct paragraph formatting on a full native
 * rebuild. The current entry's identity is managed separately by the builder. */
export function documentNativeTocEntryFormat(model: DocumentModel, entries: readonly DocumentBlock[], index: number,
  level: number, target: DocumentBlock | undefined, options: DocumentTocOptions, numbered: boolean): DocumentNativeTocEntryFormat {
  const styles = documentNativeParagraphStyleDefinitions(model), expected = `toc${level}`, defaultId = `TOC${level}`
  const canonical = styles.find(style => style.id === defaultId && styleName(style) === expected) ?? styles.find(style => styleName(style) === expected)
  const byIndex = entries[index]
  const byLevel = paragraphStyleName(byIndex, styles) === expected ? byIndex : entries.find(block => paragraphStyleName(block, styles) === expected)
  const source = paragraphStyleName(target, styles) === expected ? target : byLevel ?? entries[Math.min(index, entries.length - 1)]
  const sourceId = paragraphStyleId(source)
  const id = sourceId && paragraphStyleName(source, styles) === expected ? sourceId : String(canonical?.id ?? defaultId)
  const named = styles.find(style => style.id === id) ?? {}, defaults = documentDefaultStyle(model), inherited = textStyle(named, defaults.text)
  const oldStyle = record(record(record(source?.metadata.source).details).style)
  const oldTabs = (Array.isArray(oldStyle.tabStops) ? oldStyle.tabStops : []).map(record)
  const namedTabs = (Array.isArray(named.tabStops) ? named.tabStops : []).map(record)
  const namedPages = namedTabs.filter(tab => tab.alignment === 'right' && tab.clear !== true)
  const oldPage = oldTabs.filter(tab => tab.alignment === 'right' && tab.clear !== true).at(-1)
  const pages = namedPages.length ? namedPages : oldPage ? [oldPage] : []
  const direct = [...(numbered ? [] : oldTabs.filter(tab => tab.alignment !== 'right')), ...(options.rightAlignPageNumbers ? pages : [])]
  const tabs = new Map<number, Record<string, unknown>>(), unmapped: Record<string, unknown>[] = []
  for (const tab of [...namedTabs, ...direct]) {
    if (typeof tab.positionTwips === 'number' && Number.isSafeInteger(tab.positionTwips)) tabs.set(tab.positionTwips, tab)
    else unmapped.push(tab)
  }
  // Keep unsupported DTO records for the native writer's explicit validation;
  // an invalid/absent position must never collapse two source records.
  const nativeStyle = cloneModel({ ...named, tabStops: [...tabs.values()].sort((a, b) => Number(a.positionTwips) - Number(b.positionTwips)).concat(unmapped) })
  const style = resolveDocumentNativeParagraphStyle(nativeStyle, defaults.paragraph)
  // The fixed source uses two characters per level only for a missing Word TOC
  // style in fromTemplate mode. Character width is the resolved entry font size.
  if (!canonical && options.format === 'fromTemplate') style.indentStart = Math.max(0, level - 1) * 2 * inherited.fontSize * 4 / 3
  return { styleId: id, style, text: inherited, nativeStyle }
}
