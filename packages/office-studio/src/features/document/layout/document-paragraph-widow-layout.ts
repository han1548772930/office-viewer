import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentPaginationProgress, DocumentTextLayoutDisplay, LayoutMeasurer } from './document-layout-types'
import type { DocumentParagraphDestinationFrame, DocumentParagraphTailRequirement, DocumentSectionFlow } from './document-section-flow'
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
  destinationSpaceBefore: number | ((destination: DocumentParagraphDestinationFrame) => number)
  trailingHeight: number
  destinationTrailingHeight?: (contentHeight: number, destination: DocumentParagraphDestinationFrame) => number | DocumentParagraphTailRequirement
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
  const { block, list, flow, current, measurer, display, code, measureRow } = options
  const dynamic = flow.paragraphDestinationDependsOnCursor
  const heights = current.rows.map(row => row.height), tail = current.complete ? options.trailingHeight : 0
  const plan = planDocumentParagraphFragment(heights, 0, flow.remainingContentHeight, flow.fullPageContentHeight, true, tail,
    { rowFragments: current.rows.map(row => row.fragments), tailWidow: !options.destination && !dynamic })
  if (!options.destination && !dynamic || !plan.lineCount || current.complete && plan.lineCount >= current.rows.length) return plan
  const beforeCut = current.rows[plan.lineCount - 1]!
  // The fixed SDK explicitly excludes a multi-range preceding row here.
  if (beforeCut.fragments > 1) return plan
  const endings = heights.reduce<number[]>((values, height) => { values.push(values.at(-1)! + height); return values }, [flow.cursor])
  interface ProbeResult {
    measurement: DocumentParagraphFlowMeasurement
    destination: DocumentParagraphDestinationFrame
    room: number
    trailingHeight: number
    firstFragmentRows: number
    complete: boolean
    unresolvedWidow: boolean
  }
  let remainingProbes = 256
  const probeAt = function* (initial: DocumentParagraphDestinationFrame | undefined, sourceOffset: number,
    sourceLine: number, whole: boolean, depth = 0): Generator<DocumentPaginationProgress, ProbeResult | undefined> {
    let destination = initial
    while (destination && depth++ < 64) {
      if (--remainingProbes < 0) return undefined
      const frame = destination, room = Math.max(0, frame.column.y + frame.column.height - frame.cursor)
      if (room <= 0) return undefined
      const geometry = options.geometry(frame.column.width)
      const before = whole ? typeof options.destinationSpaceBefore === 'function' ? options.destinationSpaceBefore(frame) : options.destinationSpaceBefore : 0
      let obstacles = frame.obstacles
      if (whole && options.moveFloating) {
        const previous = new Set(options.floatingObstacles)
        const placement = documentParagraphFloatingPlacement(block, frame.page, frame.column, frame.location,
          frame.cursor + before, frame.fullContentHeight, display)
        obstacles = [...obstacles.filter(obstacle => !previous.has(obstacle)), ...documentParagraphFloatingObstacles(placement)]
      }
      const measurement = yield* measureDocumentParagraphFlowSteps({ block, list, flow, measurer, display, code,
        geometry, lineIndex: sourceLine, offset: sourceOffset,
        startY: frame.cursor, openingHeight: whole ? options.openingHeight - options.spaceBefore + before : 0, spaceBefore: before,
        maximumHeight: Math.max(room, whole ? frame.fullContentHeight : 0), overflowRows: 2,
        maximumObjectHeight: frame.fullContentHeight, available: frame.column.width, paragraphOriginX: frame.column.x, measureRow,
        wrapBands: (y, height, insetStart, insetEnd) => documentImageWrapBands({ ...frame.column,
          x: frame.column.x + insetStart, width: Math.max(1, frame.column.width - insetStart - insetEnd) },
        y, height, obstacles) })
      const tailValue = measurement.complete ? options.destinationTrailingHeight?.(measurement.height, { ...frame, obstacles }) ?? options.trailingHeight : 0
      const terminal = typeof tailValue === 'number' ? { height: tailValue, referenceFloor: 0 } : tailValue
      const destinationTail = terminal.height, rows = measurement.rows, first = rows[0]!, second = rows[1]
      if (measurement.complete && rows.at(-1)!.height + destinationTail <= frame.fullContentHeight + 1e-6)
        rows.at(-1)!.referenceFloor = Math.max(rows.at(-1)!.referenceFloor, terminal.referenceFloor)
      const opening = planDocumentParagraphFragment(rows.map(row => row.height), 0, room,
        frame.fullContentHeight, true, destinationTail, { rowFragments: rows.map(row => row.fragments), tailWidow: !frame.nextAfterContent })
      const rules = flow.paragraphPagination(block.style), keepTogether = whole && options.lineIndex === 0 && (rules.keepLines || rules.keepNext)
      let required = first.height, referenceFloor = first.referenceFloor
      if (second && first.height + second.height <= frame.fullContentHeight + 1e-6) referenceFloor = Math.max(referenceFloor, second.referenceFloor)
      if (keepTogether) {
        required = measurement.height + destinationTail
        if (measurement.complete && required <= frame.fullContentHeight + 1e-6)
          referenceFloor = Math.max(referenceFloor, measurement.referenceFloor, terminal.referenceFloor)
      } else if (!opening.lineCount && opening.requiredHeight <= frame.fullContentHeight + 1e-6) required = Math.max(required, opening.requiredHeight)
      if (frame.advanceForRequirement || first.height > room + 1e-6 && frame.advanceForOpening) {
        destination = frame.advanceForRequirement ? frame.advanceForRequirement({ height: required, referenceFloor, keepTogether })
          : frame.advanceForOpening!(first.height)
        if (!destination) return undefined
        if (destination !== frame) { yield { phase: 'paragraph-lines', completed: 0, total: 1 }; continue }
      }
      let take = Math.max(1, opening.lineCount)
      const future = rows.slice(0, take).findIndex(row => row.referenceFloor > frame.page.index)
      if (future === 0) return undefined
      if (future > 0) take = future
      const result = (count: number): ProbeResult => ({ measurement, destination: frame, room, trailingHeight: destinationTail,
        firstFragmentRows: count, complete: measurement.complete && count === rows.length, unresolvedWidow: false })
      if (measurement.complete && take === rows.length) return result(take)
      if (!frame.nextAfterContent) return result(take)
      const follow = function* (count: number): Generator<DocumentPaginationProgress, ProbeResult | undefined> {
        const height = rows.slice(0, count).reduce((sum, row) => sum + row.height, 0)
        return yield* probeAt(frame.nextAfterContent!(height), rows[count - 1]!.nextOffset, sourceLine + count, false, depth)
      }
      const next = yield* follow(take)
      if (!next) return undefined
      if (!next.unresolvedWidow && (next.firstFragmentRows !== 1 || rows[take - 1]!.fragments > 1)) return result(take)
      // A later width/decoration/tail can reduce the next visible fragment to
      // one row. Propagate that constraint back before publishing this cut.
      for (let cut = take - 1; cut >= 2; cut--) {
        const candidate = yield* follow(cut)
        if (candidate && !candidate.unresolvedWidow && (candidate.firstFragmentRows >= 2 || rows[cut - 1]!.fragments > 1)) return result(cut)
      }
      if (take <= 2) {
        const moved = yield* probeAt(frame.nextAfterContent(0), sourceOffset, sourceLine, whole, depth)
        if (moved?.complete && moved.firstFragmentRows >= 2
          && moved.measurement.height + moved.trailingHeight <= moved.room + 1e-6) return moved
      }
      return { ...result(take), unresolvedWidow: true }
    }
    return undefined
  }
  const probe = function* (cut: number, whole = false) {
    const destination = dynamic ? flow.nextParagraphFrame({ cursor: endings[cut], afterContent: cut > 0 }) : options.destination
    return yield* probeAt(destination, cut ? current.rows[cut - 1]!.nextOffset : current.rows[0]!.startOffset,
      options.lineIndex + cut, whole)
  }
  // Do not trade a fitting terminal line for an empty physical frame merely
  // to manufacture a pair in a later frame with more available height.
  const noLaterFrame = (first: ProbeResult, candidate: ProbeResult) => candidate.destination.page.index < first.destination.page.index
    || candidate.destination.page.index === first.destination.page.index
      && candidate.destination.location.column <= first.destination.location.column
  const fits = (probe: ProbeResult) => probe.measurement.referenceFloor <= probe.destination.page.index
    && probe.measurement.height + probe.trailingHeight <= probe.room + 1e-6
  const first = yield* probe(plan.lineCount)
  if (!first) return planDocumentParagraphFragment(heights, 0, flow.remainingContentHeight, flow.fullPageContentHeight, true, tail,
    { rowFragments: current.rows.map(row => row.fragments) })
  if (first.firstFragmentRows !== 1 && !first.unresolvedWidow) return plan
  // Retain two source rows on this side whenever possible. All candidate
  // offsets come from actual physical rows, including hard-break boundaries.
  for (let cut = plan.lineCount - 1; cut >= 2; cut--) {
    const moved = yield* probe(cut)
    if (!moved) { if (dynamic) continue; return plan }
    if ((!first.complete || noLaterFrame(first, moved)) && !moved.unresolvedWidow && (moved.firstFragmentRows >= 2 || current.rows[cut - 1]!.fragments > 1)) return { lineCount: cut, requiredHeight: heights[0]! }
    if ((plan.lineCount - cut) % 32 === 0) yield { phase: 'paragraph-lines', completed: plan.lineCount - cut, total: plan.lineCount }
  }
  // With only one or two prefix rows, moving the entire uncommitted fragment
  // is valid only when the destination can actually contain the remaining text.
  const whole = yield* probe(0, true)
  if (whole?.complete && (!first.complete || noLaterFrame(first, whole)) && fits(whole)) return { lineCount: 0, requiredHeight: whole.measurement.height + whole.trailingHeight, moveToNext: true }
  return plan
}
