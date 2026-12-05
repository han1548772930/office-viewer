/** Already typed spreadsheet scalars. Source identity, ACL and authoring remain in the feature layer. */
export const SPARKLINE_SAMPLE_STATE = { empty: 0, number: 1, other: 2, error: 3, hidden: 16, date: 32 } as const
export const SPARKLINE_POINT_FLAG = { gap: 1, connect: 2, gapBefore: 4, first: 8, last: 16, high: 32, low: 64, negative: 128 } as const
export const SPARKLINE_SAMPLES_LIMITS = { maxSamples: 16_000_000, maxSeries: 4096, maxPoints: 8192, workerThreshold: 4096 } as const
export type SparklineSamplesMissing = 'gap' | 'zero' | 'connect'
export interface SparklineSamplesSeries {
  sourceCount: number
  type: 'line' | 'column' | 'winloss' | 'pie'
  emptyCells: SparklineSamplesMissing
  nonNumericCells: SparklineSamplesMissing
  containHiddenCells: boolean
  dateAxis: boolean
  /** An explicit output budget. Complete samples are returned when they fit. */
  maxPoints: number
}
export interface SparklineSamplesParams { series: SparklineSamplesSeries[] }
export interface SparklineSamplesTask {
  kind: 'sparklineSamples'
  values: Float64Array
  states: Uint8Array
  /** Numeric serials are meaningful only when state has the date bit. */
  dates: Float64Array
  /** Half-open input segments, one per spec, with a final sentinel. */
  offsets: Uint32Array
  params: SparklineSamplesParams
}
export interface SparklineSamplesSummary {
  sampleCount: number
  numericCount: number
  min: number | null
  max: number | null
  dateAxis: boolean
  minDate: number | null
  maxDate: number | null
  /** Complete absolute total, including values omitted from a bounded display envelope. */
  pieTotal: number | null
}
export interface SparklineSamplesOutput {
  kind: 'sparklineSamples'
  /** Source magnitudes, including win/loss; only the painter normalizes bar heights to signs. */
  values: Float64Array
  /** Normalized 0..1 horizontal position, independent of Canvas bounds or reverse setting. */
  x: Float64Array
  /** Input position within its series, preserving source order and marker identity. */
  indices: Uint32Array
  flags: Uint8Array
  offsets: Uint32Array
  summaries: SparklineSamplesSummary[]
}
export function sparklineSamplesTaskViews(task: SparklineSamplesTask): Array<Float64Array | Uint8Array | Uint32Array> {
  return [task.values, task.states, task.dates, task.offsets]
}
export function sparklineSamplesOutputViews(output: SparklineSamplesOutput): Array<Float64Array | Uint8Array | Uint32Array> {
  return [output.values, output.x, output.indices, output.flags, output.offsets]
}
