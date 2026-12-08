import { ComputeError } from './errors.ts'
import type { SparklineSamplesParams, SparklineSamplesTask } from './sparkline-samples-protocol.ts'
import { SPARKLINE_SAMPLES_LIMITS, sparklineSamplesTaskViews } from './sparkline-samples-protocol.ts'

const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const count = (value: unknown, maximum: number): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 && value <= maximum
const keys = (value: Record<string, unknown>, allowed: readonly string[]) => Object.keys(value).every(key => allowed.includes(key))
export function validateSparklineSamplesParams(value: unknown): asserts value is SparklineSamplesParams {
  if (!record(value) || !keys(value, ['series']) || !Array.isArray(value.series) || value.series.length > SPARKLINE_SAMPLES_LIMITS.maxSeries) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图计算的系列参数无效。')
  }
  let length = 0
  for (let index = 0; index < value.series.length; index++) {
    const series = value.series[index]
    if (!record(series) || !keys(series, ['sourceCount', 'type', 'emptyCells', 'nonNumericCells', 'containHiddenCells', 'dateAxis', 'maxPoints'])
      || !count(series.sourceCount, SPARKLINE_SAMPLES_LIMITS.maxSamples) || !count(series.maxPoints, SPARKLINE_SAMPLES_LIMITS.maxPoints) || series.maxPoints < 4
      || !['line', 'column', 'winloss', 'pie'].includes(String(series.type))
      || !['gap', 'zero', 'connect'].includes(String(series.emptyCells)) || !['gap', 'zero', 'connect'].includes(String(series.nonNumericCells))
      || typeof series.containHiddenCells !== 'boolean' || typeof series.dateAxis !== 'boolean') {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图计算的系列策略或点预算无效。')
    }
    length += series.sourceCount
    if (length > SPARKLINE_SAMPLES_LIMITS.maxSamples) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图源样本超过单任务预算。')
  }
}
export function estimateSparklineSamplesMemory(params: SparklineSamplesParams): { inputBytes: number; outputBytes: number; estimatedPeakBytes: number } {
  validateSparklineSamplesParams(params)
  const inputLength = params.series.reduce((sum, series) => sum + series.sourceCount, 0)
  const outputLength = params.series.reduce((sum, series) => sum + Math.min(series.sourceCount, series.maxPoints), 0)
  return estimateSparklineSamplesMemoryForCounts(inputLength, outputLength, params.series.length)
}
export function estimateSparklineSamplesMemoryForCounts(inputLength: number, outputLength: number, seriesCount: number) {
  const offsetsBytes = (seriesCount + 1) * 4
  const inputBytes = inputLength * 17 + offsetsBytes, outputBytes = outputLength * 21 + offsetsBytes
  return { inputBytes, outputBytes, estimatedPeakBytes: inputBytes * 2 + outputBytes * 2 + outputLength * 128 + seriesCount * 256 + 8 * 1024 * 1024 }
}
export function validateSparklineSamplesTask(value: unknown): asserts value is SparklineSamplesTask {
  if (!record(value) || !keys(value, ['kind', 'values', 'states', 'dates', 'offsets', 'params']) || value.kind !== 'sparklineSamples'
    || !(value.values instanceof Float64Array) || !(value.states instanceof Uint8Array) || !(value.dates instanceof Float64Array)
    || !(value.offsets instanceof Uint32Array)) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图计算需要独立的数值、状态、日期和分段 TypedArray。')
  validateSparklineSamplesParams(value.params)
  const length = value.params.series.reduce((sum, series) => sum + series.sourceCount, 0)
  if (value.values.length !== length || value.states.length !== length || value.dates.length !== length || value.offsets.length !== value.params.series.length + 1) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图输入长度与系列合同不一致。')
  }
  let offset = 0
  for (let index = 0; index <= value.params.series.length; index++) {
    if (value.offsets[index] !== offset) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图输入分段必须覆盖完整且不重叠的样本。')
    offset += value.params.series[index]?.sourceCount ?? 0
  }
  for (const view of sparklineSamplesTaskViews(value as unknown as SparklineSamplesTask)) {
    if (!(view.buffer instanceof ArrayBuffer)) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图输入缓冲区必须可独立转移。')
    try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图输入缓冲区已经转移。') }
  }
  // Element validation runs in the Rust stepper, avoiding another unbounded main-thread scan.
}
