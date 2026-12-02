import { isRecord } from './protocol.ts'
import { validateFormulaSnapshot } from './formula-workbook-codec.ts'
import { formulaWorkbookByteLength, formulaWorkbookViews } from './formula-workbook-protocol.ts'
import { readFormulaValueBuffer } from './formula-value-buffer.ts'
import { ComputeError } from './errors.ts'
import { pivotTaskViews, pivotOutputViews, type PivotReportTask, type PivotReportOutput } from './pivot-protocol.ts'

const integer = (value: unknown, max: number): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 && value <= max
const identity = (value: unknown): value is string => typeof value === 'string' && !!value.trim() && value.length <= 4096
export function estimatePivotMemory(task: PivotReportTask) {
  const inputBytes = task.params.snapshotBytes
  let reportBytes = 0
  for (const report of task.params.reports) {
    reportBytes = Math.max(reportBytes, report.sourceRows * (report.sourceColumns * 40 + report.dimensionCount * 84 + report.valueColumns * 18 + 40))
  }
  return { inputBytes, estimatedPeakBytes: inputBytes * 4 + reportBytes + task.params.sourceCells * 512
    + task.params.maxOutputCells * 320 + 12 * 1024 * 1024 }
}
export function validatePivotTask(value: unknown): asserts value is PivotReportTask {
  if (!isRecord(value) || value.kind !== 'pivotReport' || Object.keys(value).some(key => !['kind','snapshot','params'].includes(key))
    || !isRecord(value.params)) throw new ComputeError('COMPUTE_INVALID_INPUT', '透视任务结构无效')
  const params = value.params
  if (Object.keys(params).some(key => !['sourceCells','snapshotBytes','reports','maxOutputCells'].includes(key))
    || !integer(params.sourceCells, 16_000_000) || !integer(params.snapshotBytes, 0xffff_ffff)
    || !integer(params.maxOutputCells, 2_000_000) || params.maxOutputCells < 1
    || !Array.isArray(params.reports) || params.reports.length > 256) throw new ComputeError('COMPUTE_INVALID_INPUT', '透视任务预算或报告数量无效')
  const ids = new Set<string>()
  for (const report of params.reports) {
    if (!isRecord(report) || Object.keys(report).some(key => !['id','chartId','revision','sourceRows','sourceColumns','dimensionCount','valueColumns'].includes(key))
      || !identity(report.id) || report.chartId !== undefined && !identity(report.chartId) || !integer(report.revision, Number.MAX_SAFE_INTEGER)
      || !integer(report.sourceRows, 1_048_575) || !integer(report.sourceColumns, 16_384) || !integer(report.dimensionCount,256) || !integer(report.valueColumns,256)) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '透视报告身份或列维度无效')
    }
    const key = report.chartId === undefined ? `table:${report.id}` : `chart:${report.chartId}:${report.id}`
    if (ids.has(key)) throw new ComputeError('COMPUTE_INVALID_INPUT', '透视任务重复报告身份')
    ids.add(key)
  }
  validateFormulaSnapshot(value.snapshot)
  if (formulaWorkbookByteLength(value.snapshot) !== params.snapshotBytes || value.snapshot.values.length !== params.sourceCells) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '透视快照的字节数或单元格数量与控制 DTO 不一致')
  }
  for (const view of formulaWorkbookViews(value.snapshot)) {
    if (!(view.buffer instanceof ArrayBuffer) || view.byteOffset !== 0 || view.byteLength !== view.buffer.byteLength) throw new ComputeError('COMPUTE_INVALID_INPUT', '透视输入必须独占完整 ArrayBuffer')
    try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '透视输入已被转移') }
  }
}
export function readPivotOutput(value: unknown, task: PivotReportTask): PivotReportOutput | null {
  if (!isRecord(value) || value.kind !== 'pivotReport' || !(value.detailsBytes instanceof Uint8Array)
    || !integer(value.kernelCount, Number.MAX_SAFE_INTEGER) || !integer(value.queryCount, Number.MAX_SAFE_INTEGER)
    || !integer(value.visitedRows, Number.MAX_SAFE_INTEGER) || value.reportCount !== task.params.reports.length) return null
  const data = readFormulaValueBuffer(value.data, estimatePivotMemory(task).estimatedPeakBytes)
  if (!data || data.values.length > task.params.maxOutputCells) return null
  const output: PivotReportOutput = { kind: 'pivotReport', data, detailsBytes: value.detailsBytes,
    kernelCount: value.kernelCount, queryCount: value.queryCount, visitedRows: value.visitedRows, reportCount: task.params.reports.length }
  const views = pivotOutputViews(output)
  if (views.some(view => !(view.buffer instanceof ArrayBuffer) || view.byteOffset !== 0 || view.byteLength !== view.buffer.byteLength)
    || new Set(views.map(view => view.buffer)).size !== views.length
    || views.reduce((sum,view) => sum+view.byteLength,0) > estimatePivotMemory(task).estimatedPeakBytes) return null
  return output
}
