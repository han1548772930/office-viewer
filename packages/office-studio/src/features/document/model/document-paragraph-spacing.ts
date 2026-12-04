import type { DocumentBlock, DocumentModel, DocumentParagraphStyle } from '../../../domain/model'
import { documentDefaultStyle } from './document-default-style'
import { DOCUMENT_NAMED_PARAGRAPH_STYLES, type DocumentNamedParagraphStyle } from './document-model'

export type DocumentParagraphSpacingPosition = 'before' | 'after'
export const DOCUMENT_PARAGRAPH_SPACING_FLAGS = ['beforeAutoSpacing', 'afterAutoSpacing', 'contextualSpacing'] as const
export const DOCUMENT_PARAGRAPH_AUTO_SPACING = 14 * 96 / 72
export const DOCUMENT_PARAGRAPH_SPACING_INPUT_MAXIMUM = 558.8 * 96 / 25.4
export const DOCUMENT_LINE_SPACING_MINIMUM = .3 * 96 / 25.4
export const DOCUMENT_LINE_SPACING_DEFAULT = 5 * 96 / 25.4
export const DOCUMENT_LINE_SPACING_INPUT_MAXIMUM = 1320 * 96 / 25.4
export function assertDocumentParagraphSpacingPosition(position: unknown): asserts position is DocumentParagraphSpacingPosition {
  if (position !== 'before' && position !== 'after') throw new RangeError('Paragraph spacing position must be before or after')
}
export function documentParagraphHasSpacing(style: Partial<DocumentParagraphStyle>, position: DocumentParagraphSpacingPosition): boolean {
  return (style[position === 'before' ? 'spaceBefore' : 'spaceAfter'] ?? 0) > .001 * 96 / 25.4
}
function record(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}
/** Same-value writes must remain explicit when an inherited flag is saved. */
export function markDocumentParagraphSpacingAuthored(block: DocumentBlock, patch: Partial<DocumentParagraphStyle>): void {
  const resolution = record(block.metadata.univerParagraphPaginationResolution)
  if (resolution.version !== 1) return
  const authored = new Set(Array.isArray(resolution.authored) ? resolution.authored.filter(value => typeof value === 'string') : [])
  for (const field of DOCUMENT_PARAGRAPH_SPACING_FLAGS) if (Object.hasOwn(patch, field)) authored.add(field)
  resolution.authored = [...authored]
}
/** Physical values override automatic spacing unless this transaction also sets the mode. */
export function documentExplicitParagraphSpacingPatch<T extends Partial<DocumentParagraphStyle>>(patch: T): T {
  return { ...patch,
    ...(patch.spaceBefore !== undefined && patch.beforeAutoSpacing === undefined ? { beforeAutoSpacing: false } : {}),
    ...(patch.spaceAfter !== undefined && patch.afterAutoSpacing === undefined ? { afterAutoSpacing: false } : {}) }
}
/** The first selected paragraph determines the shared add/remove action. */
export function documentToggleParagraphSpacingPatch(model: DocumentModel, first: DocumentBlock, position: DocumentParagraphSpacingPosition):
  Partial<DocumentParagraphStyle> {
  assertDocumentParagraphSpacingPosition(position)
  const field = position === 'before' ? 'spaceBefore' : 'spaceAfter'
  if (documentParagraphHasSpacing(first.style, position)) return { [field]: 0 }
  const named = first.metadata.namedStyleType
  const publicResolution = record(first.metadata.univerParagraphPaginationResolution)
  const publicInherited = record(publicResolution.inheritedStyle)
  const officeInherited = record(record(first.metadata.officeParagraphSpacingSource).inherited)
  const officeValue = officeInherited[position === 'before' ? 'spaceBeforePx' : 'spaceAfterPx']
  const inherited = typeof first.metadata.documentParagraphStyleIdentity === 'string' && first.metadata.documentParagraphStyleIdentity.startsWith('named:')
    ? undefined : typeof publicResolution.styleId === 'string' ? publicInherited[field] : officeValue ?? publicInherited[field]
  const baseline = typeof inherited === 'number' && Number.isFinite(inherited) ? inherited
    : typeof named === 'string' && Object.hasOwn(DOCUMENT_NAMED_PARAGRAPH_STYLES, named)
    ? DOCUMENT_NAMED_PARAGRAPH_STYLES[named as DocumentNamedParagraphStyle][field] : documentDefaultStyle(model).paragraph[field]
  return { [field]: baseline > .001 * 96 / 25.4 ? baseline : 16 }
}
