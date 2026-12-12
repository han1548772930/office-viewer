import type { DocumentBlock } from '../../../domain/model'
import type { DocumentCodeTabGrid } from '../code-blocks/document-code-tabs'
import { documentParagraphDirection } from '../layout/document-bidi-line'
import { documentParagraphTabs } from '../layout/document-paragraph-tabs'
import { documentTocPageTab } from './document-toc-layout'

const record = (value: unknown): Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}

export interface DocumentTocTitleTabs {
  grid: DocumentCodeTabGrid
  offsets: ReadonlySet<number>
}

/** Preserved tabs share the native/default grid. Explicit marker/page destinations
 * take precedence; a cleared page stop returns to the paragraph's real grid. */
export function documentTocTitleTabs(block: DocumentBlock, defaultStepPx = 36, noTabHangIndent?: boolean,
  locale?: string, tabCharacterGrid?: number): DocumentTocTitleTabs | undefined {
  const toc = record(block.metadata.documentToc)
  if (toc.role !== 'entry' || documentParagraphDirection(block) === 'rtl') return undefined
  const pageTab = documentTocPageTab(block)
  // A full regeneration has replaced the old resolved paragraph tab source.
  const reset = record(toc.numberingTabContext).resolvedParagraphFormatting === true
  const raw = record(record(record(block.metadata.source).details).style).tabStops
  return documentParagraphTabs(block, { defaultStepPx, locale, tabCharacterGrid,
    noTabHangIndent: noTabHangIndent ?? record(toc.numberingTabContext).noTabHangIndent === true,
    excludedOffsets: pageTab ? new Set([pageTab.offset]) : undefined,
    ...(reset ? { sourceStops: Array.isArray(raw) ? raw : [] } : {}) })
}
