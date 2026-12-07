import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { ComputeError } from '../../compute/errors.ts'
import { createFormulaExpressionSession } from '../formula/formula-engine.ts'
import type { FormulaRecalculationSession } from '../formula/formula-engine.ts'
import type { FormulaCellAddress, FormulaResolvedReference } from '../formula/formula-types.ts'
import { FormulaIterationPending } from '../formula/formula-iteration.ts'
import { hasFormulaExternalSheetId } from '../formula/formula-external-sources.ts'
import { assertChartPreparationCurrent, assertChartPreparationMemory, chartPreparationBudget,
  type ChartComputePreparationContext } from './chart-compute-lifecycle.ts'

export interface ChartNativeFormulaRead { sheetId: string; range: CellRange }

/** One lazy instance of the workbook's existing evaluator resolves all current
 * helper expressions. It never finishes or publishes a recalculation candidate.
 * Range policy runs before source values are read, including dynamic parameters,
 * formula dependencies, merged cells and the final returned reference. */
export class ChartNativeFormulaSource {
  private readonly session: FormulaRecalculationSession
  private readonly seen = new Set<string>()
  private readonly pending: ChartNativeFormulaRead[] = []
  private readonly sourceSheets: ReadonlySet<string>
  private failure: unknown
  private keyBytes = 0
  private checks = 0
  private readonly context: ChartComputePreparationContext
  private readonly engineBytes: number
  private readonly retainedBytes: () => number

  private readonly workbook: WorkbookModel
  constructor(workbook: WorkbookModel, context: ChartComputePreparationContext,
    engineBytes: number, retainedBytes: () => number) {
    this.workbook = workbook

    this.context = context
    this.engineBytes = engineBytes
    this.retainedBytes = retainedBytes
    this.assertMemory()
    this.sourceSheets = new Set(workbook.sheets.map(sheet => sheet.id))
    const remaining = chartPreparationBudget(context) - engineBytes - retainedBytes()
    this.session = createFormulaExpressionSession(workbook, {
      maxCalculatedCells: Math.min(1_000_000, Math.max(0, Math.floor(remaining / 48))),
      canReadRange: (sheet, range) => this.readable(sheet, range),
    })
  }

  *resolve(formula: string, sheetId: string, address: Pick<FormulaCellAddress, 'row' | 'column'>):
    Generator<void, FormulaResolvedReference | undefined, void> {
    for (;;) {
      assertChartPreparationCurrent(this.context)
      try {
        const reference = this.session.readExpressionReference(formula, sheetId, () => {}, address)
        // Formula policies deliberately convert a denial into #REF!. Preserve
        // its original permission/cancellation/budget reason outside that API.
        if (this.failure !== undefined) throw this.failure
        this.assertMemory()
        if (reference.kind === 'reference') {
          // Calculated arrays have a temporary evaluator sheet, rather than a
          // forwarded worksheet cell. Keep their reads, without inventing a
          // source row/column for visibility on a transformed value.
          return this.sourceSheets.has(reference.sheetId) ? reference : undefined
        }
        if (reference.code === '#NAME?' || reference.code === '#GETTING_DATA') {
          throw new ComputeError('COMPUTE_INVALID_INPUT', '原生图表数据公式尚未解析到当前工作簿来源。',
            JSON.stringify({ code: 'chart.native-source-unresolved', formulaError: reference.code }))
        }
        // A scalar expression or an ordinary formula error has no forwarded
        // point. Its actual source reads still enter the permission footprint.
        return undefined
      } catch (error) {
        if (!(error instanceof FormulaIterationPending)) throw error
        if (this.failure !== undefined) throw this.failure
        this.assertMemory()
        yield
      }
    }
  }

  takeReads(): ChartNativeFormulaRead[] { return this.pending.splice(0) }
  get estimatedBytes(): number {
    // Derived arrays remain in the shared evaluator's memo until this trace
    // ends. Charge them with the index/read footprint in the same admission.
    return this.engineBytes + (this.session?.calculatedCells ?? 0) * 48 + this.keyBytes + this.pending.length * 128
  }

  private readable(sheet: SpreadsheetSheet, range: CellRange): boolean {
    if (this.failure !== undefined) return false
    try {
      if (++this.checks % 128 === 0) assertChartPreparationCurrent(this.context)
      // A projection must be backed by a real cached external sheet. Its
      // owning workbook was authorized before tracing; local parameter and
      // conditional-branch reads still pass through the normal range guard.
      if (!this.sourceSheets.has(sheet.id) && hasFormulaExternalSheetId(this.workbook, sheet.id)) return true
      this.context.assertNativeSourceRead?.(sheet.id, range)
      const key = `${sheet.id}:${range.startRow}:${range.endRow}:${range.startCol}:${range.endCol}`
      if (!this.seen.has(key)) {
        this.seen.add(key)
        this.keyBytes += 64 + key.length * 2
        this.pending.push({ sheetId: sheet.id, range: { ...range } })
        this.assertMemory()
      }
      return true
    } catch (error) { this.failure = error; return false }
  }

  private assertMemory(): void {
    assertChartPreparationMemory(this.retainedBytes() + this.estimatedBytes, this.context)
  }
}
