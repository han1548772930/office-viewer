import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentPaginationProgress, DocumentTextLayoutDisplay, LayoutMeasurer } from './document-layout-types'
import type { DocumentSectionFlow } from './document-section-flow'
import type { DocumentImageTextRow, ParagraphGeometry, measureDocumentImageTextRowSteps } from './document-paragraph-layout'

interface ParagraphFlowMeasurementOptions {
  block: DocumentBlock
  list?: ParagraphListMarker
  flow: DocumentSectionFlow
  measurer: LayoutMeasurer
  display?: DocumentTextLayoutDisplay
  code?: DocumentCodeConfig
  geometry: ParagraphGeometry
  openingHeight: number
  spaceBefore: number
  /** The production row wrapper is injected to keep measurement independent of placement. */
  measureRow: typeof measureDocumentImageTextRowSteps
}

/** Probe actual float bands without consuming a cursor, publishing glyphs or
 * moving anchors. Stop after a page's capacity proves the keep impossible. */
export function* measureDocumentParagraphFlowSteps(options: ParagraphFlowMeasurementOptions):
Generator<DocumentPaginationProgress, { height: number; referenceFloor: number }> {
  const { block, list, flow, measurer, display, code, geometry, measureRow } = options
  const start = flow.cursor
  let y = start, offset = 0, lineIndex = 0, referenceFloor = 0
  while (true) {
    const before = lineIndex === 0 ? options.spaceBefore : 0
    const leading = lineIndex === 0 ? options.openingHeight : 0
    const borderLeading = leading - before, indent = lineIndex === 0 ? geometry.firstIndent : geometry.indent
    let probeHeight = 1, row: DocumentImageTextRow, rowTop = y
    while (true) {
      const bands = flow.imageWrapBandsAt(y + before, probeHeight + borderLeading, indent, geometry.rightIndent)
      row = yield* measureRow(block, list, flow.column.width, bands, measurer, display, code, lineIndex, offset, flow.fullPageContentHeight)
      rowTop = bands[0]!.y - before
      if (row.height <= probeHeight + 1e-6) break
      probeHeight = row.height
    }
    y = rowTop + leading + row.height
    referenceFloor = Math.max(referenceFloor, flow.referencePageFloor(row.fragments.flatMap(fragment => fragment.raw.glyphs
      .filter(glyph => glyph.note?.role === 'reference').map(glyph => glyph.run.id))))
    if (row.complete || y - start > flow.fullPageContentHeight + 1e-6) return { height: y - start, referenceFloor }
    if (row.nextOffset <= offset) throw new RangeError('段落实际行测量未推进来源位置。')
    offset = row.nextOffset; lineIndex++
  }
}
