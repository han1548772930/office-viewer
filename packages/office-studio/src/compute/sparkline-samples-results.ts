import type { SparklineSamplesOutput, SparklineSamplesParams, SparklineSamplesSummary } from './sparkline-samples-protocol.ts'
import { isCompleteArrayBufferView } from '../platform/wasm/task-protocol.ts'

const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value)
const count = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0
const optionalFinite = (value: unknown) => value === null || finite(value)
function summary(value: unknown, sourceCount: number): value is SparklineSamplesSummary {
  return record(value) && Object.keys(value).every(key => ['sampleCount', 'numericCount', 'min', 'max', 'dateAxis', 'minDate', 'maxDate', 'pieTotal'].includes(key))
    && count(value.sampleCount) && count(value.numericCount) && value.numericCount <= value.sampleCount && value.sampleCount <= sourceCount
    && optionalFinite(value.min) && optionalFinite(value.max) && (value.numericCount === 0 ? value.min === null && value.max === null
      : finite(value.min) && finite(value.max) && value.min <= value.max)
    && typeof value.dateAxis === 'boolean' && optionalFinite(value.minDate) && optionalFinite(value.maxDate)
    && (value.minDate === null ? value.maxDate === null : finite(value.minDate) && finite(value.maxDate) && value.minDate <= value.maxDate)
    && optionalFinite(value.pieTotal) && (value.pieTotal === null || Number(value.pieTotal) >= 0)
}
export function readSparklineSamplesOutput(value: unknown, params: SparklineSamplesParams): SparklineSamplesOutput | undefined {
  if (!record(value) || value.kind !== 'sparklineSamples' || !(value.values instanceof Float64Array) || !(value.x instanceof Float64Array)
    || !(value.indices instanceof Uint32Array) || !(value.flags instanceof Uint8Array) || !(value.offsets instanceof Uint32Array)
    || !Array.isArray(value.summaries) || value.summaries.length !== params.series.length || value.offsets.length !== params.series.length + 1
    || value.x.length !== value.values.length || value.indices.length !== value.values.length || value.flags.length !== value.values.length || value.offsets[0] !== 0) return undefined
  const views = [value.values, value.x, value.indices, value.flags, value.offsets]
  if (views.some(view => !isCompleteArrayBufferView(view))
    || new Set(views.map(view => view.buffer)).size !== views.length) return undefined
  for (let seriesIndex = 0; seriesIndex < params.series.length; seriesIndex++) {
    const series = params.series[seriesIndex]!, start = value.offsets[seriesIndex]!, end = value.offsets[seriesIndex + 1]!
    if (start > end || end > value.values.length || end - start > series.maxPoints || !summary(value.summaries[seriesIndex], series.sourceCount)
      || value.summaries[seriesIndex].dateAxis !== series.dateAxis) return undefined
    let previous = -1
    for (let index = start; index < end; index++) {
      const pointFlags = value.flags[index]!, pointIndex = value.indices[index]!, pointValue = value.values[index]!, x = value.x[index]!
      if (!finite(pointValue) || !finite(x) || x < 0 || x > 1 || pointIndex >= series.sourceCount || (pointFlags & 3) === 3
        || (pointFlags & 3) !== 0 && (pointFlags & ~7) !== 0 || series.type !== 'pie' && pointIndex <= previous) return undefined
      previous = pointIndex
    }
  }
  if (value.offsets[params.series.length] !== value.values.length) return undefined
  return value as unknown as SparklineSamplesOutput
}
