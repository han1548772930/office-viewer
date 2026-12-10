import type { DocumentParagraphStyle } from '../../domain/model'
import { DOCUMENT_PARAGRAPH_STYLE_FIELDS } from '../../features/document/services/document-settings'
import { DOCUMENT_LINE_SPACING_INPUT_MAXIMUM, DOCUMENT_LINE_SPACING_MINIMUM } from '../../features/document/model/document-paragraph-spacing'

export const DOCUMENT_PARAGRAPH_SETTING_FIELDS = DOCUMENT_PARAGRAPH_STYLE_FIELDS

export type DocumentParagraphSettingField = typeof DOCUMENT_PARAGRAPH_SETTING_FIELDS[number]
export type DocumentParagraphNumericField = 'indentStart' | 'indentEnd' | 'indentFirstLine' | 'hanging' | 'spaceBefore' | 'spaceAfter' | 'lineHeight'
export type DocumentParagraphSpacingRule = NonNullable<DocumentParagraphStyle['spacingRule']>
export interface DocumentParagraphLineMetrics { glyphLineHeight: number; renderedLineHeight: number }

export function documentParagraphSettingsStyle(style: Partial<DocumentParagraphStyle>): Required<DocumentParagraphStyle> {
  return {
    direction: style.direction ?? 'auto', align: style.align ?? 'left', indent: style.indent ?? 0,
    lineHeight: style.lineHeight ?? 1.5, spaceBefore: style.spaceBefore ?? 0, spaceAfter: style.spaceAfter ?? 8,
    indentStart: style.indentStart ?? (style.indent ?? 0) * 24, indentEnd: style.indentEnd ?? 0,
    indentFirstLine: style.indentFirstLine ?? 0, hanging: style.hanging ?? 0,
    spacingRule: style.spacingRule ?? 'auto', wordWrap: style.wordWrap ?? false, snapToGrid: style.snapToGrid ?? false,
    keepLines: style.keepLines ?? false, keepNext: style.keepNext ?? false,
    widowControl: style.widowControl ?? false, pageBreakBefore: style.pageBreakBefore ?? false,
    beforeAutoSpacing: style.beforeAutoSpacing ?? false, afterAutoSpacing: style.afterAutoSpacing ?? false, contextualSpacing: style.contextualSpacing ?? false,
  }
}

export function isDocumentParagraphSpacingRule(value: unknown): value is DocumentParagraphSpacingRule {
  return value === 'auto' || value === 'atLeast' || value === 'exact'
}

/** Univer docs-ui line-spacing.ts: convert from the measured line rather than resetting the rule. */
export function changeDocumentParagraphSpacingRule(
  value: number, currentRule: DocumentParagraphSpacingRule, nextRule: DocumentParagraphSpacingRule,
  metrics?: DocumentParagraphLineMetrics, _fontSize = 11,
): number {
  if (currentRule === nextRule) return value
  const rendered = metrics?.renderedLineHeight, glyph = metrics?.glyphLineHeight
  if (nextRule === 'auto') {
    if (!rendered || !glyph || !Number.isFinite(rendered) || !Number.isFinite(glyph) || rendered <= 0 || glyph <= 0) return 1.5
    return Math.round(Math.min(5, Math.max(1, rendered / glyph)) * 100) / 100
  }
  // Without a measured line, Univer uses DEFAULT_STYLES.fs (11), not the selected run's font.
  const height = rendered && Number.isFinite(rendered) && rendered > 0 ? rendered : 11 * value
  return Math.round(height * 10000) / 10000
}

export function documentParagraphLineSpacingInput(rule: DocumentParagraphSpacingRule) {
  return rule === 'auto' ? { min: .5, max: 132, step: .01, precision: 2 }
    : { min: Math.ceil(DOCUMENT_LINE_SPACING_MINIMUM * 100) / 100, max: DOCUMENT_LINE_SPACING_INPUT_MAXIMUM, step: .1, precision: 2 }
}
