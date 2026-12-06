import { ComputeError } from '../../compute/errors.ts'

export interface SheetRangePosition {
  row: number; col: number; rowOffset: number; colOffset: number
  sourceRowOffset: number; sourceColOffset: number; ordinal: number
}
export interface SheetRangeAxes {
  sourceRows: number; sourceColumns: number; direction: 'copy' | 'up' | 'down' | 'left' | 'right'
  paired?: boolean
}
export interface SheetRangeWorkerExecution {
  maxCells: number; maxEntries: number; maxBytes: number
  positions(rows: readonly number[], columns: readonly number[], axes: SheetRangeAxes): Iterable<SheetRangePosition>
}

// This scope belongs to one active compute Worker task. It is never installed
// by a main-thread command. The Worker rejects reentry and clears it on every
// success/error/cancel path, including while draining a resumable planner.
let execution: SheetRangeWorkerExecution | undefined
export function hasSheetRangeWorkerExecution(): boolean { return execution !== undefined }
export async function withSheetRangeWorkerExecution<T>(owner: SheetRangeWorkerExecution, action: () => Promise<T>): Promise<T> {
  if (execution) throw new ComputeError('COMPUTE_NOT_READY', '范围计算任务不能重入')
  execution = owner
  try { return await action() } finally { execution = undefined }
}
export function sheetRangeLimit(sync: number, kind: 'cells' | 'entries' | 'bytes' = 'cells'): number {
  return execution ? kind === 'cells' ? execution.maxCells : kind === 'entries' ? execution.maxEntries : execution.maxBytes : sync
}
export function assertSheetRangeWork(count: number, synchronousLimit: number, message: string, kind: 'cells' | 'entries' | 'bytes' = 'cells'): void {
  if (!Number.isSafeInteger(count) || count < 0 || count > sheetRangeLimit(synchronousLimit, kind)) {
    if (execution) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '范围计算的单元格、资源或输出超过任务预算', message)
    throw new RangeError(message)
  }
}
export function* sheetRangePositions(rows: readonly number[], columns: readonly number[], axes: SheetRangeAxes): Generator<SheetRangePosition> {
  if (execution) { yield* execution.positions(rows, columns, axes); return }
  const mod = (value: number, length: number) => (value % length + length) % length
  const vertical = axes.direction === 'up' || axes.direction === 'down'
  for (let r = 0; r < rows.length; r++) for (let c = axes.paired ? r : 0; c < (axes.paired ? r + 1 : columns.length); c++) {
    const ordinal = vertical ? axes.direction === 'up' ? r - rows.length : axes.sourceRows + r
      : axes.direction === 'left' ? c - columns.length : axes.direction === 'right' ? axes.sourceColumns + c : r
    yield { row: rows[r]!, col: columns[c]!, rowOffset: r, colOffset: c,
      sourceRowOffset: axes.direction === 'copy' ? r % axes.sourceRows : vertical ? mod(ordinal, axes.sourceRows) : r,
      sourceColOffset: axes.direction === 'copy' ? c % axes.sourceColumns : vertical ? c : mod(ordinal, axes.sourceColumns), ordinal }
  }
}
export function drainSheetRangePlan<T>(plan: Generator<number, T>): T {
  for (;;) { const step = plan.next(); if (step.done) return step.value }
}
