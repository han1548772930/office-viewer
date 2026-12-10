import type { DocumentDefaultStyle, DocumentModel } from '../../../domain/model'

export interface DocumentTocFont {
  fontFamily?: string
  eastAsiaFontFamily?: string
  eastAsiaFontTheme?: string
  fontHint?: string
}

export interface DocumentTocStyleSource {
  version: 1
  hyperlinkStyleId?: string
  hyperlinkFont?: DocumentTocFont
  unresolved?: string
}

const record = (value: unknown): Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}

/** Rust resolves character-style inheritance and theme fonts; JS validates the
 * sparse typed context and never interprets retained styles.xml. */
export function normalizeDocumentTocStyleSource(value: unknown): DocumentTocStyleSource | undefined {
  if (value === undefined) return undefined
  const source = record(value)
  if (source.version !== 1 || Object.keys(source).some(key => !['version', 'hyperlinkStyleId', 'hyperlinkFont', 'unresolved'].includes(key)))
    throw new TypeError('原生目录字体来源版本或字段无效。')
  const string = (value: unknown, maximum = 4096, diagnostic = false): string | undefined => {
    if (value === undefined) return undefined
    if (typeof value !== 'string' || !value.trim() || value.length > maximum
      || /\p{Cc}/u.test(diagnostic ? value.replace(/[\t\r\n]/g, '') : value)) throw new TypeError('原生目录字体来源的文本字段无效。')
    return value
  }
  const hyperlinkStyleId = string(source.hyperlinkStyleId, 1024), unresolved = string(source.unresolved, 65536, true)
  let hyperlinkFont: DocumentTocFont | undefined
  if (source.hyperlinkFont !== undefined) {
    const font = record(source.hyperlinkFont)
    if (!source.hyperlinkFont || typeof source.hyperlinkFont !== 'object' || Array.isArray(source.hyperlinkFont)
      || Object.keys(font).some(key => !['fontFamily', 'eastAsiaFontFamily', 'eastAsiaFontTheme', 'fontHint'].includes(key)))
      throw new TypeError('原生目录链接字体字段无效。')
    hyperlinkFont = Object.fromEntries(Object.entries(font).map(([key, value]) => [key, string(value)]))
  }
  return { version: 1, ...(hyperlinkStyleId === undefined ? {} : { hyperlinkStyleId }),
    ...(hyperlinkFont === undefined ? {} : { hyperlinkFont }), ...(unresolved === undefined ? {} : { unresolved }) }
}

export function documentTocStyleSource(model: Pick<DocumentModel, 'metadata'>): DocumentTocStyleSource | undefined {
  return normalizeDocumentTocStyleSource(model.metadata?.documentTocStyleSource ?? record(model.metadata?.source).documentTocStyleSource)
}

/** Fixed resolveEntryHyperlinkFont changes only the heading's font families.
 * Its color, underline and the page-number style remain with the TOC paragraph. */
export function documentNativeTocHyperlinkFont(model: Pick<DocumentModel, 'metadata'>, hyperlinks: boolean): Partial<DocumentDefaultStyle['text']> | undefined {
  if (!hyperlinks) return undefined
  const source = documentTocStyleSource(model)
  if (source?.unresolved) throw new RangeError('原生目录链接字体来源尚未解析，无法全量更新目录。')
  const font = source?.hyperlinkFont
  if (!font) return undefined
  return { ...(font.fontFamily === undefined ? {} : { fontFamily: font.fontFamily }),
    ...(font.eastAsiaFontFamily === undefined ? {} : { eastAsiaFontFamily: font.eastAsiaFontFamily }) }
}
