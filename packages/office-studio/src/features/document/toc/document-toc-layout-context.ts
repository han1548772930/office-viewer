import type { DocumentModel } from '../../../domain/model'
import type { DocumentTextLayoutDisplay } from '../layout/document-layout-types'
import { documentNoTabHangIndent } from '../model/document-compatibility'
import { documentTocTitleTabOffsets } from './document-toc-sources'

const record = (value: unknown): Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}

/** Existing Rust metadata owns native settings. The absent layout setting uses
 * fixed v1.6.3 getCharSpaceConfig's 36px fallback, not a space-width estimate. */
export function documentTocDefaultTabStop(model: Pick<DocumentModel, 'metadata'>): number {
  const source = record(model.metadata?.source), twips = source.defaultTabStopTwips ?? record(source.metadata).defaultTabStopTwips
  if (twips !== undefined) {
    if (typeof twips !== 'number' || !Number.isSafeInteger(twips) || twips <= 0 || twips > 31680) throw new RangeError('文档默认制表位必须为有效原生 twips。')
    return twips / 15
  }
  const pixels = record(model.metadata?.documentStyle ?? source.documentStyle).defaultTabStop
  if (pixels === undefined) return 36
  if (typeof pixels !== 'number' || !Number.isFinite(pixels) || pixels <= 0 || pixels > 31680 / 15) throw new RangeError('文档默认制表位超出布局容量。')
  return pixels
}

/** One transient native TOC context serves body, cell, story and inspection layout. */
export function documentTocLayoutContext(model: DocumentModel): Pick<DocumentTextLayoutDisplay, 'tocTitleTabOffsets' | 'tocNoTabHangIndent' | 'tocDefaultTabStop' | 'tabCharacterGrid'> {
  const noTabHangIndent = documentNoTabHangIndent(model)
  const source = record(model.metadata?.source), style = record(model.metadata?.documentStyle ?? source.documentStyle)
  const charSpace = style.charSpace === undefined ? 0 : style.charSpace, useGrid = style.gridType === 2 || style.gridType === 3
  return { tocTitleTabOffsets: documentTocTitleTabOffsets(model), tocDefaultTabStop: documentTocDefaultTabStop(model),
    ...(useGrid && typeof charSpace === 'number' && Number.isFinite(charSpace) && charSpace >= 0 ? { tabCharacterGrid: charSpace } : {}),
    ...(noTabHangIndent === undefined ? {} : { tocNoTabHangIndent: noTabHangIndent }) }
}
