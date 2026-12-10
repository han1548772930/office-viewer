import type { DocumentParagraphStyle } from '../../../domain/model'

const record = (value: unknown): Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const finite = (value: unknown, fallback = 0): number => typeof value === 'number' && Number.isFinite(value) ? value : fallback
const positive = (value: unknown, fallback: number): number => { const parsed = finite(value, fallback); return parsed > 0 ? parsed : fallback }
const pointToPixel = (value: number): number => value * 96 / 72
const optionalNumber = (value: unknown): number | undefined => typeof value === 'number' && Number.isFinite(value) ? value : undefined

/** Native DTO normalization is shared by imported paragraphs and regenerated
 * TOC named styles. Style inheritance remains the Rust parser's responsibility. */
export function normalizeDocumentNativeParagraphStyle(style: Record<string, unknown>): DocumentParagraphStyle {
  if (style.direction !== undefined && style.direction !== null && style.direction !== 'auto' && style.direction !== 'ltr' && style.direction !== 'rtl') {
    throw new TypeError('原生段落文字方向无效。')
  }
  const indent = record(style.indent), spacing = record(style.spacing)
  for (const [owner, field] of [[spacing, 'beforeAutoSpacing'], [spacing, 'afterAutoSpacing'], [style, 'contextualSpacing']] as const) {
    if (owner[field] !== undefined && owner[field] !== null && typeof owner[field] !== 'boolean') {
      throw new TypeError('原生段落间距开关必须为布尔值。')
    }
  }
  const indentPixels = (twips: string, points: string, legacy: string): number | undefined => {
    const raw = optionalNumber(indent[twips])
    if (raw !== undefined) return raw / 15
    const pt = optionalNumber(indent[points])
    if (pt !== undefined) return pointToPixel(pt)
    const old = optionalNumber(indent[legacy])
    return old === undefined ? undefined : old / 15
  }
  const left = indentPixels('leftTwips', 'leftPt', 'left')
  const right = indentPixels('rightTwips', 'rightPt', 'right')
  const firstLine = indentPixels('firstLineTwips', 'firstLinePt', 'firstLine')
  const hanging = indentPixels('hangingTwips', 'hangingPt', 'hanging')
  const spacingRule = spacing.lineRule === 'exact' || spacing.lineRule === 'atLeast' ? spacing.lineRule : 'auto'
  const lineTwips = optionalNumber(spacing.lineTwips)
  return {
    align: style.align === 'center' || style.align === 'right' || style.align === 'justify' ? style.align : 'left',
    ...(style.direction === 'auto' || style.direction === 'ltr' || style.direction === 'rtl' ? { direction: style.direction } : {}),
    indent: 0,
    ...(left === undefined ? {} : { indentStart: left }),
    ...(right === undefined ? {} : { indentEnd: right }),
    ...(firstLine === undefined ? {} : { indentFirstLine: firstLine }),
    ...(hanging === undefined ? {} : { hanging }),
    spacingRule,
    lineHeight: lineTwips === undefined ? positive(spacing.lineMultiplier, spacingRule === 'auto' ? 1.5 : 20) : Math.max(spacingRule === 'auto' ? 0.01 : 1, lineTwips / (spacingRule === 'auto' ? 240 : 15)),
    spaceBefore: Math.max(0, optionalNumber(spacing.beforeTwips) !== undefined ? finite(spacing.beforeTwips) / 15 : pointToPixel(finite(spacing.beforePt, finite(spacing.before) / 20))),
    spaceAfter: Math.max(0, optionalNumber(spacing.afterTwips) !== undefined ? finite(spacing.afterTwips) / 15 : pointToPixel(finite(spacing.afterPt, finite(spacing.after, 120) / 20))),
    ...(typeof spacing.beforeAutoSpacing === 'boolean' ? { beforeAutoSpacing: spacing.beforeAutoSpacing } : {}),
    ...(typeof spacing.afterAutoSpacing === 'boolean' ? { afterAutoSpacing: spacing.afterAutoSpacing } : {}),
    ...(typeof style.contextualSpacing === 'boolean' ? { contextualSpacing: style.contextualSpacing } : {}),
    ...(typeof style.wordWrap === 'boolean' ? { wordWrap: style.wordWrap } : {}),
    ...(typeof style.snapToGrid === 'boolean' ? { snapToGrid: style.snapToGrid } : {}),
    ...(typeof style.keepLines === 'boolean' ? { keepLines: style.keepLines } : {}),
    ...(typeof style.keepNext === 'boolean' ? { keepNext: style.keepNext } : {}),
    ...(typeof style.widowControl === 'boolean' ? { widowControl: style.widowControl } : {}),
    ...(typeof style.pageBreakBefore === 'boolean' ? { pageBreakBefore: style.pageBreakBefore } : {}),
  }
}

/** Merge only parser-resolved values over the document's native defaults. This
 * is a unit conversion, not another paragraph-style cascade. */
export function resolveDocumentNativeParagraphStyle(style: Record<string, unknown>, defaults: DocumentParagraphStyle): DocumentParagraphStyle {
  const indent = Object.fromEntries(([
    ['leftTwips', defaults.indentStart ?? defaults.indent * 24], ['rightTwips', defaults.indentEnd],
    ['firstLineTwips', defaults.indentFirstLine], ['hangingTwips', defaults.hanging],
  ] as const).flatMap(([key, value]) => typeof value === 'number' ? [[key, value * 15]] : []))
  const spacing = {
    beforeTwips: defaults.spaceBefore * 15, afterTwips: defaults.spaceAfter * 15,
    lineTwips: defaults.lineHeight * (defaults.spacingRule === 'exact' || defaults.spacingRule === 'atLeast' ? 15 : 240),
    lineRule: defaults.spacingRule ?? 'auto',
    ...(defaults.beforeAutoSpacing === undefined ? {} : { beforeAutoSpacing: defaults.beforeAutoSpacing }),
    ...(defaults.afterAutoSpacing === undefined ? {} : { afterAutoSpacing: defaults.afterAutoSpacing }),
  }
  return normalizeDocumentNativeParagraphStyle({ ...defaults, ...style,
    indent: { ...indent, ...record(style.indent) }, spacing: { ...spacing, ...record(style.spacing) } })
}
