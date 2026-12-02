/** Derived row-major bits mark source cells hidden by an imported native
 * vector's current worksheet. They are not authored values or another cache. */
export interface ChartRecordVisibility { hidden: Uint8Array; fieldCount: number }
export function chartRecordFieldVisible(source: { recordVisibility?: ChartRecordVisibility; visibleFields?: number[] }, row: number, field: number): boolean {
  if (source.visibleFields && !source.visibleFields.includes(field)) return false
  const visibility = source.recordVisibility
  if (!visibility) return true
  const index = row * visibility.fieldCount + field
  return (visibility.hidden[index >>> 3]! & (1 << (index & 7))) === 0
}
import { CHART_PREPARATION_CHUNK } from './chart-compute-lifecycle.ts'


/** A hidden source role excludes the whole plotted point. Keep this reason
 * separate from legitimate blank/invalid data so the zero policy cannot revive
 * it. Aligned grouped series also use these bits for non-member source rows. */
export function chartSeriesPointVisible(series: { hiddenPoints?: Uint8Array }, row: number): boolean {
  return !series.hiddenPoints || (series.hiddenPoints[row >>> 3]! & (1 << (row & 7))) === 0
}

export function* chartHiddenPointsSteps(source: { records: unknown[]; recordVisibility?: ChartRecordVisibility; visibleFields?: number[] },
  fields: readonly number[]): Generator<void, Uint8Array | undefined, void> {
  if (!source.recordVisibility && !source.visibleFields) return undefined
  const visible = source.visibleFields ? new Set(source.visibleFields) : undefined
  const globallyHidden = Boolean(visible && fields.some(field => !visible.has(field)))
  if (!source.recordVisibility && !globallyHidden) return undefined
  const hidden = new Uint8Array(Math.ceil(source.records.length / 8))
  let anyHidden = false, work = 0
  for (let row = 0; row < source.records.length; row++) {
    let excluded = globallyHidden
    for (const field of fields) {
      if (source.recordVisibility) {
        const bit = row * source.recordVisibility.fieldCount + field
        excluded ||= (source.recordVisibility.hidden[bit >>> 3]! & (1 << (bit & 7))) !== 0
      }
      if (++work % CHART_PREPARATION_CHUNK === 0) yield
    }
    if (excluded) { hidden[row >>> 3]! |= 1 << (row & 7); anyHidden = true }
    if (++work % CHART_PREPARATION_CHUNK === 0) yield
  }
  return anyHidden ? hidden : undefined
}
