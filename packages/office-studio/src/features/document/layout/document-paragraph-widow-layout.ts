import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentPaginationProgress, DocumentTextLayoutDisplay, LayoutMeasurer } from './document-layout-types'
import type { DocumentParagraphDestinationFrame, DocumentSectionFlow } from './document-section-flow'
import type { ParagraphGeometry, measureDocumentImageTextRowSteps } from './document-paragraph-layout'
import { documentImageWrapBands, type DocumentImageObstacle } from './document-image-layout'
import { measureDocumentParagraphFlowSteps, type DocumentParagraphFlowMeasurement } from './document-paragraph-flow-measurement'
import { planDocumentParagraphFragment, type DocumentParagraphFragmentPlan } from './document-pagination-rules'
import { documentParagraphFloatingObstacles, documentParagraphFloatingPlacement } from './document-paragraph-floating'

interface DestinationWidowOptions {
  block: DocumentBlock
  list?: ParagraphListMarker
  flow: DocumentSectionFlow
  destination?: DocumentParagraphDestinationFrame
  current: DocumentParagraphFlowMeasurement
  lineIndex: number
  openingHeight: number
  spaceBefore: number
  destinationSpaceBefore: number
  trailingHeight: number
  moveFloating: boolean
  floatingObstacles: readonly DocumentImageObstacle[]
  measurer: LayoutMeasurer
  display?: DocumentTextLayoutDisplay
  code?: DocumentCodeConfig
  geometry: (width: number) => ParagraphGeometry
  measureRow: typeof measureDocumentImageTextRowSteps
}

/** Decide a cut from the destination's actual source suffix. Moving one old
 * narrow row is insufficient when several old rows collapse into one new row. */
export function* planDocumentParagraphDestinationWidow(options: DestinationWidowOptions): Generator<DocumentPaginationProgress, DocumentParagraphFragmentPlan> {
  const { block, list, flow, destination, current, measurer, display, code, measureRow } = options
  const heights = current.rows.map(row => row.height), tail = current.complete ? options.trailingHeight : 0
  const plan = planDocumentParagraphFragment(heights, 0, flow.remainingContentHeight, flow.fullPageContentHeight, true, tail,
    { rowFragments: current.rows.map(row => row.fragments), tailWidow: !destination })
  if (!destination || !plan.lineCount || current.complete && plan.lineCount >= current.rows.length) return plan
  const beforeCut = current.rows[plan.lineCount - 1]!
  // The fixed SDK explicitly excludes a multi-range preceding row here.
  const room = Math.max(0, destination.column.y + destination.column.height - destination.cursor)
  if (beforeCut.fragments > 1 || room <= 0) return plan
  const geometry = options.geometry(destination.column.width)
  const probe = (cut: number, whole = false) => {
    const before = whole ? options.destinationSpaceBefore : 0
    let obstacles = destination.obstacles
    if (whole && options.moveFloating) {
      const previous = new Set(options.floatingObstacles)
      const placement = documentParagraphFloatingPlacement(block, destination.page, destination.column, destination.location,
        destination.cursor + before, destination.fullContentHeight, display)
      obstacles = [...obstacles.filter(obstacle => !previous.has(obstacle)), ...documentParagraphFloatingObstacles(placement)]
    }
    return measureDocumentParagraphFlowSteps({ block, list, flow, measurer, display, code,
      geometry, lineIndex: options.lineIndex + cut,
      offset: cut ? current.rows[cut - 1]!.nextOffset : current.rows[0]!.startOffset,
      startY: destination.cursor, openingHeight: whole ? options.openingHeight - options.spaceBefore + before : 0, spaceBefore: before,
      maximumRows: whole ? undefined : 2, maximumHeight: room, maximumObjectHeight: destination.fullContentHeight,
      available: destination.column.width, measureRow,
      wrapBands: (y, height, insetStart, insetEnd) => documentImageWrapBands({ ...destination.column,
        x: destination.column.x + insetStart, width: Math.max(1, destination.column.width - insetStart - insetEnd) },
      y, height, obstacles) })
  }
  const fits = (measurement: DocumentParagraphFlowMeasurement) => measurement.referenceFloor <= destination.page.index
    && measurement.height + (measurement.complete ? options.trailingHeight : 0) <= room + 1e-6
  const first = yield* probe(plan.lineCount)
  if (!first.complete || first.rows.length !== 1 || !fits(first)) return plan
  // Retain two source rows on this side whenever possible. All candidate
  // offsets come from actual physical rows, including hard-break boundaries.
  for (let cut = plan.lineCount - 1; cut >= 2; cut--) {
    const moved = yield* probe(cut)
    if (!fits(moved)) return plan
    if (moved.rows.length >= 2 || current.rows[cut - 1]!.fragments > 1) return { lineCount: cut, requiredHeight: heights[0]! }
    if ((plan.lineCount - cut) % 32 === 0) yield { phase: 'paragraph-lines', completed: plan.lineCount - cut, total: plan.lineCount }
  }
  // With only one or two prefix rows, moving the entire uncommitted fragment
  // is valid only when the destination can actually contain the remaining text.
  const whole = yield* probe(0, true)
  if (whole.complete && fits(whole)) return { lineCount: 0, requiredHeight: whole.height + options.trailingHeight, moveToNext: true }
  return plan
}
