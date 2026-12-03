import type { DocumentBlock } from '../../../domain/model'

export interface DocumentHorizontalLineBorder {
  width: number
  padding: number
  color: string
  style: 'solid' | 'dot' | 'dash'
  nativeStyle?: string
}

export const DOCUMENT_HORIZONTAL_LINE_BORDER: DocumentHorizontalLineBorder = { width: 1, padding: 5, color: '#CDD0D8', style: 'solid' }

export function documentHorizontalLineBorder(block: DocumentBlock): DocumentHorizontalLineBorder {
  return (block.metadata.documentDividerBorder as DocumentHorizontalLineBorder | undefined) ?? DOCUMENT_HORIZONTAL_LINE_BORDER
}

/** Fixed Univer getDocumentBorderBands: alternating ink and transparent bands. */
export function documentParagraphBorderBands(border: DocumentHorizontalLineBorder): number[] {
  const width = border.width
  if (!(width > 0)) return []
  switch (border.nativeStyle ?? 'single') {
    case 'single': case 'thick': case 'dotted': case 'dashed': case 'dashSmallGap': case 'dotDash': case 'dotDotDash': return [width]
    case 'double': return [width, width, width]
    case 'triple': return [width, width, width, width, width]
    case 'thickThinSmallGap': return [width / 4, width / 4, width]
    case 'thinThickSmallGap': return [width, width / 4, width / 4]
    case 'thinThickThinSmallGap': return [width / 4, width / 4, width, width / 4, width / 4]
    default: return []
  }
}

export const DOCUMENT_PARAGRAPH_BORDER_FIELDS = ['borderTop', 'borderLeft', 'borderBottom', 'borderRight', 'borderBetween'] as const
export type DocumentParagraphBorderField = typeof DOCUMENT_PARAGRAPH_BORDER_FIELDS[number]
export type DocumentParagraphBorderValue = Record<string, unknown> | null

const record = (value: unknown): Record<string, unknown> | undefined => value !== null && typeof value === 'object' && !Array.isArray(value)
  ? value as Record<string, unknown> : undefined

/** Fixed v1.6.0 getColorStyle uses this Office palette for public color.th. */
export function documentParagraphBorderColor(value: unknown): string | undefined {
  const color = record(value), rgb = typeof value === 'string' ? value : color?.rgb
  if (color?.auto || typeof rgb === 'string' && /^#?auto$/i.test(rgb.trim())) return 'auto'
  if (typeof rgb === 'string' && rgb) return /^[a-f\d]{6}$/i.test(rgb) ? '#' + rgb : rgb
  const palette = ['#000000', '#FFFFFF', '#44546A', '#E7E6E6', '#4472C4', '#ED7D31', '#A5A5A5', '#70AD47', '#5B9BD5', '#70AD47', '#0563C1', '#954F72']
  return typeof color?.th === 'number' && Number.isInteger(color.th) ? palette[color.th] : undefined
}

function paragraphBorderSource(block: DocumentBlock, field: DocumentParagraphBorderField): unknown {
  const source = record(block.metadata.univerBodyParagraphSource), paragraph = record(source?.paragraph) ?? source
  const inherited = record(record(block.metadata.univerParagraphPaginationResolution)?.inherited)
  const style = record(paragraph?.paragraphStyle)
  const native = record(record(block.metadata.documentParagraphBorderSource)?.borders)
  const value = style && Object.hasOwn(style, field) ? style[field]
    : inherited && Object.hasOwn(inherited, field) ? inherited[field] : native?.[field]
  const quote = record(block.metadata.documentQuoteBorderSource)
  // The decorated quote already paints its verified generated rail. Author
  // edits detach that provenance and must continue through ordinary borders.
  if (field === 'borderLeft' && quote?.version === 1 && typeof quote.quoteId === 'string'
    && record(quote.generated) && JSON.stringify(value) === JSON.stringify(quote.generated)) return undefined
  return value
}

/** Border groups use the complete author set, including theme identity and native line style. */
export function documentHasSameParagraphBorders(first: DocumentBlock, second: DocumentBlock): boolean {
  let hasBorder = false
  for (const field of DOCUMENT_PARAGRAPH_BORDER_FIELDS) {
    const a = record(paragraphBorderSource(first, field)), b = record(paragraphBorderSource(second, field))
    if (!a && !b) continue
    if (!a || !b) return false
    hasBorder = true
    const signature = (border: Record<string, unknown>): unknown[] => {
      const color = record(border.color), unit = (value: unknown) => record(value)?.v ?? value
      return [typeof border.color === 'string' ? border.color : color?.rgb, color?.th, color?.auto,
        unit(border.width), unit(border.padding), unit(border.dashStyle), border.style,
        border.themeColor, border.themeTint, border.themeShade]
    }
    const left = signature(a), right = signature(b)
    if (left.some((value, index) => value !== right[index])) return false
  }
  return hasBorder
}

/** Text paragraphs retain the original public border; inherited values never replace an explicit override. */
export function documentParagraphBorderForField(block: DocumentBlock, field: DocumentParagraphBorderField): DocumentHorizontalLineBorder | undefined {
  return documentParagraphBorderValue(paragraphBorderSource(block, field))
}

export function documentParagraphBorderValue(value: unknown): DocumentHorizontalLineBorder | undefined {
  if (value !== undefined && value !== null && !record(value)) throw new TypeError('段落边框必须是对象或 null。')
  const border = record(value)
  if (!border || !Object.keys(border).length) return undefined
  const numeric = (value: unknown, fallback: number): number => {
    if (value === undefined || value === null) return fallback
    const unit = record(value)?.v
    if (typeof value === 'number') return value
    if (typeof unit === 'number') return unit
    throw new TypeError('段落边框数值无效。')
  }
  const width = numeric(border.width, 1), padding = numeric(border.padding, 0), dash = numeric(border.dashStyle, 1)
  if (![width, padding].every(Number.isFinite) || width < 0 || padding < 0 || ![0, 1, 2, 3].includes(dash)) {
    throw new RangeError('段落边框的宽度、间距或线型无效。')
  }
  if (border.style !== undefined && (typeof border.style !== 'string' || !/^[a-zA-Z][a-zA-Z\d]{0,63}$/.test(border.style))) throw new TypeError('段落边框原生线型无效。')
  if (border.color !== undefined && border.color !== null && typeof border.color !== 'string') {
    const color = record(border.color)
    if (!color || color.rgb !== undefined && color.rgb !== null && typeof color.rgb !== 'string'
      || color.th !== undefined && (typeof color.th !== 'number' || !Number.isInteger(color.th) || color.th < 0 || color.th > 11)
      || color.auto !== undefined && ![true, false, 0, 1].some(value => value === color.auto)) throw new TypeError('段落边框颜色无效。')
  }
  return { width, padding, color: documentParagraphBorderColor(border.color) ?? '#000000', style: dash === 2 ? 'dot' : dash === 3 ? 'dash' : 'solid',
    ...(typeof border.style === 'string' ? { nativeStyle: border.style } : {}) }
}

export function documentParagraphBottomBorder(block: DocumentBlock): DocumentHorizontalLineBorder | undefined {
  return documentParagraphBorderForField(block, 'borderBottom')
}
