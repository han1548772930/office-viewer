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

/** Text paragraphs retain the original public border; inherited values never replace an explicit override. */
export function documentParagraphBorderForField(block: DocumentBlock, field: DocumentParagraphBorderField): DocumentHorizontalLineBorder | undefined {
  const record = (value: unknown): Record<string, unknown> | undefined => value !== null && typeof value === 'object' && !Array.isArray(value)
    ? value as Record<string, unknown> : undefined
  const source = record(block.metadata.univerBodyParagraphSource), paragraph = record(source?.paragraph) ?? source
  const inherited = record(record(block.metadata.univerParagraphPaginationResolution)?.inherited)
  const style = record(paragraph?.paragraphStyle)
  const native = record(record(block.metadata.documentParagraphBorderSource)?.borders)
  const raw = style && Object.hasOwn(style, field) ? style[field]
    : inherited && Object.hasOwn(inherited, field) ? inherited[field] : native?.[field]
  const border = record(raw)
  if (!border || !Object.keys(border).length) return undefined
  const numeric = (value: unknown, fallback: number): number => {
    const unit = record(value)?.v
    return typeof value === 'number' ? value : typeof unit === 'number' ? unit : fallback
  }
  const width = numeric(border.width, 1), padding = numeric(border.padding, 0), dash = numeric(border.dashStyle, 1)
  if (![width, padding].every(Number.isFinite) || width < 0 || padding < 0 || ![0, 1, 2, 3].includes(dash)) {
    throw new RangeError('段落边框的宽度、间距或线型无效。')
  }
  const color = typeof border.color === 'string' ? border.color : record(border.color)?.auto ? 'auto' : record(border.color)?.rgb
  return { width, padding, color: typeof color === 'string' ? color : '#000000', style: dash === 2 ? 'dot' : dash === 3 ? 'dash' : 'solid',
    ...(typeof border.style === 'string' ? { nativeStyle: border.style } : {}) }
}

export function documentParagraphBottomBorder(block: DocumentBlock): DocumentHorizontalLineBorder | undefined {
  return documentParagraphBorderForField(block, 'borderBottom')
}
