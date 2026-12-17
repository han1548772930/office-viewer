import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentGridMetrics, DocumentTextLayoutDisplay } from '../layout/document-layout-types'
import { documentNoTabHangIndent, documentPreservesManualBreakSpacing, normalizeDocumentCompatibility } from '../model/document-compatibility'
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

function characterGrid(style: Record<string, unknown>): number | undefined {
  if (style.gridType !== 2 && style.gridType !== 3) return undefined
  // A retained Word grid kind without a mapped character width must not
  // collapse every tab. Public grids still follow the engine's zero fallback.
  if (style.charSpace === undefined && record(style.officeStudio).nativeGridType === style.gridType) return undefined
  const width = style.charSpace ?? 0
  return typeof width === 'number' && Number.isFinite(width) ? Math.max(0, width) : undefined
}

function gridMetrics(section: Record<string, unknown>, document: Record<string, unknown>): DocumentGridMetrics | undefined {
  const { gridType, charSpace, linePitch = 15.6 } = section
  const spacing = (gridType === 2 || gridType === 3) && typeof charSpace === 'number' && Number.isFinite(charSpace) && charSpace !== 0
    ? charSpace : undefined
  const pitch = (gridType === 1 || gridType === 2) && typeof linePitch === 'number' && Number.isFinite(linePitch) && linePitch > 0
    ? linePitch : undefined
  if (spacing === undefined && pitch === undefined) return
  const adjust = section.adjustLineHeightInTable ?? document.adjustLineHeightInTable
  return { spacing, centered: gridType === 3, pitch, adjustInTable: adjust === 1 || adjust === true }
}

/** Local section ids belong to the block tree. A section without a character
 * grid resets its predecessor, even on the same physical page. Child layout
 * flows have their own synthetic first section, so bind once at the owner. */
export function documentSectionTabDisplay(display: DocumentTextLayoutDisplay, sectionId: string): DocumentTextLayoutDisplay {
  const { sectionTabGrids, sectionGridMetrics, ...local } = display
  if (!sectionTabGrids && !sectionGridMetrics) return display
  return { ...local,
    gridMetrics: sectionGridMetrics?.has(sectionId) ? sectionGridMetrics.get(sectionId) : display.gridMetrics,
    tabCharacterGrid: sectionTabGrids?.has(sectionId) ? sectionTabGrids.get(sectionId) : display.tabCharacterGrid }
}

/** One transient native TOC context serves body, cell, story and inspection layout. */
export function documentTocLayoutContext(model: DocumentModel): Pick<DocumentTextLayoutDisplay, 'tocTitleTabOffsets' | 'doNotExpandShiftReturn' | 'tocNoTabHangIndent' | 'tocDefaultTabStop' | 'tabCharacterGrid' | 'sectionTabGrids' | 'gridMetrics' | 'sectionGridMetrics'> {
  const noTabHangIndent = documentNoTabHangIndent(model)
  const source = record(model.metadata?.source), style = record(model.metadata?.documentStyle ?? source.documentStyle)
  const sectionTabGrids = new Map<string, number | undefined>()
  const sectionGridMetrics = new Map<string, DocumentGridMetrics | undefined>()
  const nativeAdjust = normalizeDocumentCompatibility(model.metadata?.documentCompatibility)?.adjustLineHeightInTable
  const document = nativeAdjust === undefined ? style : { ...style, adjustLineHeightInTable: nativeAdjust }
  const legacy = characterGrid(style), legacyMetrics = gridMetrics(document, document)
  const add = (id: string, value: unknown) => {
    const section = record(value)
    if (section.gridType !== undefined || section.charSpace !== undefined || section.linePitch !== undefined) {
      sectionTabGrids.set(id, characterGrid(section))
      sectionGridMetrics.set(id, gridMetrics(section, document))
    }
  }
  add('first', model.metadata?.univerBodyFirstSectionSource)
  for (const block of model.blocks) if (block.type === DocBlockType.SectionBreak) add(block.id, block.metadata.univerBodySectionSource)
  const initial = sectionTabGrids.has('first') ? sectionTabGrids.get('first') : legacy
  const metrics = sectionGridMetrics.has('first') ? sectionGridMetrics.get('first') : legacyMetrics
  if (sectionTabGrids.size) {
    if (!sectionTabGrids.has('first')) sectionTabGrids.set('first', legacy)
    for (const block of model.blocks) if (block.type === DocBlockType.SectionBreak && !sectionTabGrids.has(block.id)) sectionTabGrids.set(block.id, legacy)
    for (const id of sectionTabGrids.keys()) if (!sectionGridMetrics.has(id)) sectionGridMetrics.set(id, legacyMetrics)
  }
  return { tocTitleTabOffsets: documentTocTitleTabOffsets(model), tocDefaultTabStop: documentTocDefaultTabStop(model),
    ...(initial === undefined ? {} : { tabCharacterGrid: initial }),
    ...(metrics ? { gridMetrics: metrics } : {}),
    ...(sectionTabGrids.size ? { sectionTabGrids, sectionGridMetrics } : {}),
    ...(documentPreservesManualBreakSpacing(model) ? { doNotExpandShiftReturn: true } : {}),
    ...(noTabHangIndent === undefined ? {} : { tocNoTabHangIndent: noTabHangIndent }) }
}
