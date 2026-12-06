import type { DocumentBlock } from '../../../domain/model'
import type { DocumentLayout } from './document-layout-types'
import { DocumentColumnBalanceOverflow, type DocumentSectionFlow } from './document-section-flow'
import { columnBalanceFragment, columnBalanceReplay, sameColumnBalanceCoverage, type DocumentColumnBalanceReplay } from './document-column-balance-coverage'

export type { DocumentColumnBalanceReplay } from './document-column-balance-coverage'

const EPSILON = 1e-6
const COARSE_STEPS = 16
const REFINE_STEPS = 20

/** Replay complete source objects and paragraph suffixes at their actual
 * column widths. No measured line/object is redistributed into another width. */
export function balanceDocumentSection(layout: DocumentLayout, flow: DocumentSectionFlow, source: readonly DocumentBlock[],
  replay: (request: DocumentColumnBalanceReplay, trial: DocumentSectionFlow) => DocumentLayout): boolean {
  const section = flow.section, columns = section.columns
  const belongs = (item: { page: number; sectionFragment?: number; sectionId?: string }) => item.page === flow.page.index
    && item.sectionFragment === section.fragment && item.sectionId === section.sectionId
  if (!flow.paginationEnabled || columns.length < 2 || section.hasExplicitColumnBreak || columns.at(-1)?.full) return false
  const before = columnBalanceFragment(layout, belongs), request = columnBalanceReplay(layout, source, belongs)
  if (!request) return false
  const ceiling = Math.min(section.height, section.usedHeight)
  if (ceiling <= EPSILON) return false
  const selection: { best?: DocumentLayout; flow?: DocumentSectionFlow; height: number } = { height: section.usedHeight }
  const imageOwners = new Set(before.images.map(image => image.blockId))
  for (const table of before.tableFragments ?? []) imageOwners.add(table.tableId)
  let firstFeasible = Number.POSITIVE_INFINITY
  const trialAt = (height: number): boolean => {
    const trial = flow.columnBalanceTrial(height, imageOwners)
    let candidate: DocumentLayout
    try { candidate = replay(request, trial) } catch (error) {
      if (error instanceof DocumentColumnBalanceOverflow) return false
      throw error
    }
    const measured = trial.section
    if (measured.usedHeight > height + EPSILON || !sameColumnBalanceCoverage(before, candidate)) return false
    if (measured.usedHeight < selection.height - EPSILON) { selection.best = candidate; selection.flow = trial; selection.height = measured.usedHeight }
    return true
  }
  // Unequal widths and keeps can make feasibility nonmonotone. Sample the
  // whole interval first; refinement retains only actually completed trials.
  for (let step = 1; step <= COARSE_STEPS; step++) {
    const height = ceiling * step / COARSE_STEPS
    if (trialAt(height)) firstFeasible = Math.min(firstFeasible, height)
  }
  if (Number.isFinite(firstFeasible)) {
    let low = Math.max(0, firstFeasible - ceiling / COARSE_STEPS), high = firstFeasible
    for (let step = 0; step < REFINE_STEPS && high - low > 0.01; step++) {
      const middle = (low + high) / 2
      if (trialAt(middle)) high = middle
      else low = middle
    }
  }
  if (!selection.best) return false
  const candidate = selection.best, candidateSection = candidate.pages[0]!.sections[0]!
  const location = { sectionId: section.sectionId, sectionFragment: section.fragment }
  const replacedHeadings = new Set(before.lines.filter(line => line.start === 0).map(line => line.target.cellBlockId ?? line.target.blockId))
  flow.commitColumnBalance(candidateSection, selection.flow, imageOwners)
  layout.lines = [...layout.lines.filter(line => !belongs(line)), ...candidate.lines.map(line => ({ ...line, ...location }))]
  layout.cells = [...layout.cells.filter(cell => !belongs(cell)), ...candidate.cells.map(cell => ({ ...cell, ...location }))]
  layout.images = [...layout.images.filter(image => !belongs(image)), ...candidate.images.map(image => ({ ...image, ...location }))]
  layout.dividers = [...layout.dividers.filter(divider => !belongs(divider)), ...candidate.dividers.map(divider => ({ ...divider, ...location }))]
  if (layout.tableFragments || candidate.tableFragments) layout.tableFragments = [...(layout.tableFragments ?? []).filter(table => !belongs(table)), ...(candidate.tableFragments ?? []).map(table => ({ ...table, ...location }))]
  if (layout.containers || candidate.containers) layout.containers = [...(layout.containers ?? []).filter(container => !belongs(container)), ...(candidate.containers ?? []).map(container => ({ ...container, ...location }))]
  if (layout.sourceBreaks || candidate.sourceBreaks) layout.sourceBreaks = [...(layout.sourceBreaks ?? []).filter(source => !belongs(source)), ...(candidate.sourceBreaks ?? []).map(source => ({ ...source, ...location }))]
  if (layout.structureFragments || candidate.structureFragments) layout.structureFragments = [...(layout.structureFragments ?? []).filter(source => !belongs(source)), ...(candidate.structureFragments ?? []).map(source => ({ ...source, ...location }))]
  layout.headings = [...layout.headings.filter(heading => heading.page !== flow.page.index || !replacedHeadings.has(heading.id)), ...candidate.headings]
  return true
}
