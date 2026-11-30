import type { FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
import { estimateFormulaRecalculationMemory } from './formula-recalculation-tasks.ts'
/** The optional ceiling is chosen from this job's actual encoded input.
 * Reserve working space for numeric continuations and callback packets; the
 * explicit caller ceiling still fails clearly if its estimate cannot fit. */
export function defaultFormulaCalculatedCellBudget(snapshot: FormulaWorkbookSnapshot, previous: FormulaWorkbookSnapshot | undefined,
  memoryBudget: number): number {
  const sourceCells = snapshot.values.length, previousCells = previous?.values.length ?? 0
  const base = estimateFormulaRecalculationMemory({ kind: 'formulaRecalculation', snapshot, ...(previous ? { previous } : {}),
    params: { sourceCells, previousCells, maxCalculatedCells: 0, userId: 'budget', now: 0, randomSeed: 0 } }).estimatedPeakBytes
  return Math.min(1_000_000, Math.max(0, Math.floor((memoryBudget * 0.7 - base) / 565)))
}
