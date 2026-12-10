import type { DocumentBlock } from '../../../domain/model'
import type { DocumentCodeNativeTabStop, DocumentCodeTabGrid } from '../code-blocks/document-code-tabs'
import { documentCodeDecimalFormat } from '../code-blocks/document-code-decimal'
import { documentParagraphDirection } from '../layout/document-bidi-line'
import { runText } from '../model/document-model'
import { documentTextFields } from '../model/document-text-fields'
import { documentTocPageResultField } from './document-toc-instructions'

const record = (value: unknown): Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}

export interface DocumentTocTitleTabs {
  grid: DocumentCodeTabGrid
  offsets: ReadonlySet<number>
}

/** Preserved title tabs share the text engine's native tab grid. Marker and page
 * destinations remain explicit and take precedence in that same engine. */
export function documentTocTitleTabs(block: DocumentBlock, defaultStepPx = 36, noTabHangIndent?: boolean,
  locale?: string): DocumentTocTitleTabs | undefined {
  const toc = record(block.metadata.documentToc)
  if (toc.role !== 'entry' || documentParagraphDirection(block) === 'rtl') return undefined
  const text = runText(block.runs), pages = new Set(documentTextFields(block).filter(documentTocPageResultField)
    .filter(field => !field.endBlockId || field.endBlockId === block.id).map(field => field.startOffset - 1))
  const offsets = new Set([...text.matchAll(/\t/g)].map(match => match.index).filter(offset => !pages.has(offset)))
  if (!offsets.size) return undefined
  if (!Number.isFinite(defaultStepPx) || defaultStepPx <= 0) throw new RangeError('目录标题的默认制表网格无效。')
  const details = record(record(block.metadata.source).details), native = record(details.officeParagraphTabs)
  // A full regeneration has replaced the old resolved paragraph tab source.
  const reset = record(toc.numberingTabContext).resolvedParagraphFormatting === true
  const raw = !reset && native.version === 1 && Array.isArray(native.stops) ? native.stops : record(details.style).tabStops
  const stops = new Map<number, DocumentCodeNativeTabStop>(), bars = new Set<number>()
  for (const value of Array.isArray(raw) ? raw : []) {
    const stop = record(value)
    if (typeof stop.positionTwips !== 'number' || !Number.isSafeInteger(stop.positionTwips) || stop.positionTwips < 0) return undefined
    const positionPx = stop.positionTwips / 15
    if (stop.clear === true || stop.alignment === 'clear') { stops.delete(positionPx); bars.delete(positionPx); continue }
    if (stop.alignment === 'bar') { stops.delete(positionPx); bars.add(positionPx); continue }
    const alignment = stop.alignment === undefined || stop.alignment === 'start' ? 'left' : stop.alignment === 'end' ? 'right' : stop.alignment
    const leader = stop.leader === undefined || stop.leader === 'none' ? 'none' : stop.leader === 'dot' ? 'dots'
      : stop.leader === 'hyphen' ? 'dashes' : stop.leader === 'underscore' ? 'underline' : stop.leader === 'middleDot' ? 'middleDots' : undefined
    if (!['left', 'center', 'right', 'decimal'].includes(String(alignment)) || leader === undefined) return undefined
    bars.delete(positionPx)
    stops.set(positionPx, { positionPx, alignment: alignment as DocumentCodeNativeTabStop['alignment'], leader })
  }
  const start = block.style.indentStart ?? block.style.indent * 24
  // Fixed getParagraphTabStops adds a hanging stop without changing the model.
  const noHangingStop = noTabHangIndent ?? record(toc.numberingTabContext).noTabHangIndent === true
  if ((block.style.hanging ?? 0) > 0 && !noHangingStop && !stops.has(start))
    stops.set(start, { positionPx: start, alignment: 'left', leader: 'none' })
  const nativeStops = [...stops.values()].sort((a, b) => a.positionPx - b.positionPx)
  return { offsets, grid: { stepPx: defaultStepPx, defaultStepPx, direction: 'ltr', nativeStops,
    ...(bars.size ? { barsPx: [...bars].sort((a, b) => a - b) } : {}),
    ...(nativeStops.some(stop => stop.alignment === 'decimal') ? { decimal: documentCodeDecimalFormat(locale) } : {}) } }
}
