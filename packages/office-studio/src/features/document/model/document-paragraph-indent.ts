import type { DocumentParagraphStyle } from '../../../domain/model'

/** ONLYOFFICE Word OL: ordinary paragraphs advance on a 12.5 mm left grid. */
export const DOCUMENT_PARAGRAPH_INDENT_STEP = 12.5 * 96 / 25.4
export const DOCUMENT_PARAGRAPH_INDENT_INPUT_LIMIT = 558.7 * 96 / 25.4

export function documentNextParagraphIndent(style: Pick<DocumentParagraphStyle, 'indent' | 'indentStart'>, direction: -1 | 1): number {
  if (direction !== -1 && direction !== 1) throw new RangeError('Paragraph indentation direction must be -1 or 1')
  const current = style.indentStart ?? style.indent * 24
  if (!Number.isFinite(current)) throw new RangeError('Paragraph left indentation must be finite')
  if (current < 0) return 0
  const slot = current / DOCUMENT_PARAGRAPH_INDENT_STEP
  // Imported twips and mm-to-px conversion can straddle an exact grid boundary.
  const nearest = Math.round(slot), aligned = Math.abs(slot - nearest) < 1e-9 ? nearest : slot
  const next = Math.max(0, direction === 1 ? Math.floor(aligned) + 1 : Math.ceil(aligned) - 1) * DOCUMENT_PARAGRAPH_INDENT_STEP
  if (!Number.isFinite(next)) throw new RangeError('Paragraph left indentation exceeds the numeric range')
  return next
}
