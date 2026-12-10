import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentPaginationProgress, DocumentTextLayoutDisplay, LayoutMeasurer, LayoutRect } from './document-layout-types'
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
  startY?: number
  lineIndex?: number
  offset?: number
  maximumRows?: number
  maximumHeight?: number
  maximumObjectHeight?: number
  /** Widow planning needs two physical rows beyond the proposed page cut. */
  overflowRows?: number
  available?: number
  paragraphOriginX?: number
  wrapBands?: (y: number, height: number, insetStart: number, insetEnd: number) => LayoutRect[]
  /** The production row wrapper is injected to keep measurement independent of placement. */
  measureRow: typeof measureDocumentImageTextRowSteps
}

export interface DocumentParagraphFlowRow {
  height: number
  startOffset: number
  nextOffset: number
  fragments: number
  referenceFloor: number
}

export interface DocumentParagraphFlowMeasurement {
  height: number
  referenceFloor: number
  complete: boolean
  rows: DocumentParagraphFlowRow[]
}

/** Probe actual float bands without consuming a cursor, publishing glyphs or
 * moving anchors. Stop after a page's capacity proves the keep impossible. */
export function* measureDocumentParagraphFlowSteps(options: ParagraphFlowMeasurementOptions):
Generator<DocumentPaginationProgress, DocumentParagraphFlowMeasurement> {
  const { block, list, flow, measurer, display, code, geometry, measureRow } = options
  const start = options.startY ?? flow.cursor, maximum = options.maximumHeight ?? flow.fullPageContentHeight
  const rows: DocumentParagraphFlowRow[] = [], wrapBands = options.wrapBands ?? flow.imageWrapBandsAt.bind(flow)
  let y = start, offset = options.offset ?? 0, lineIndex = options.lineIndex ?? 0, referenceFloor = 0, overflows = 0
  while (true) {
    const before = lineIndex === 0 ? options.spaceBefore : 0
    const leading = lineIndex === 0 ? options.openingHeight : 0
    const borderLeading = leading - before, indent = lineIndex === 0 ? geometry.firstIndent : geometry.indent
    let probeHeight = 1, row: DocumentImageTextRow, rowTop = y
    while (true) {
      const bands = wrapBands(y + before, probeHeight + borderLeading, indent, geometry.rightIndent)
      row = yield* measureRow(block, list, options.available ?? flow.column.width, bands, measurer, display, code, lineIndex, offset,
        options.maximumObjectHeight ?? flow.fullPageContentHeight, code !== undefined, options.paragraphOriginX ?? flow.column.x)
      rowTop = bands[0]!.y - before
      if (row.height <= probeHeight + 1e-6) break
      probeHeight = row.height
    }
    const nextY = rowTop + leading + row.height
    const rowFloor = flow.referencePageFloor(row.fragments.flatMap(fragment => fragment.raw.glyphs
      .filter(glyph => glyph.note?.role === 'reference').map(glyph => glyph.run.id)))
    rows.push({ height: nextY - y, startOffset: offset, nextOffset: row.nextOffset, fragments: row.fragments.length, referenceFloor: rowFloor })
    y = nextY; referenceFloor = Math.max(referenceFloor, rowFloor)
    if (y - start > maximum + 1e-6) overflows++
    if (row.complete || rows.length >= (options.maximumRows ?? Number.POSITIVE_INFINITY)
      || overflows > 0 && overflows >= (options.overflowRows ?? 0)) return { height: y - start, referenceFloor, complete: row.complete, rows }
    if (row.nextOffset <= offset) throw new RangeError('段落实际行测量未推进来源位置。')
    offset = row.nextOffset; lineIndex++
  }
}
