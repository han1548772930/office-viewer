import type { SpreadsheetSheet } from '../../domain/model'
import { sheetAxisEditSegments, sheetAxisMaximum, type SheetAxisEdit, type SheetAxisInterval } from '../../domain/sheet-axis-structure'

interface AxisIdentityRun { origin: string; first: number; length: number }
interface SheetAxisIdentityState { version: 1; row?: AxisIdentityRun[]; column?: AxisIdentityRun[] }
const metadataKey = 'officeAxisIdentity'

/** Follow a contiguous imported range without expanding the sparse axis runs. */
export function currentSheetAxisInterval(sheet: SpreadsheetSheet, axis: SheetAxisEdit['axis'], interval: SheetAxisInterval): SheetAxisInterval | undefined {
  const state = sheet.metadata?.[metadataKey] as SheetAxisIdentityState | undefined
  const runs = state?.version === 1 ? state[axis] : undefined
  if (!runs) return interval
  let start: number | undefined, cursor = 0, next = interval.start
  for (const run of runs) {
    if (run.origin === 'original') {
      const first = Math.max(interval.start, run.first), last = Math.min(interval.end, run.first + run.length - 1)
      if (first <= last) {
        const at = cursor + first - run.first
        if (first !== next || start !== undefined && at !== start + first - interval.start) return undefined
        start ??= at
        next = last + 1
        if (next > interval.end) return { start, end: start + interval.end - interval.start }
      }
    }
    cursor += run.length
  }
  return undefined
}

/** Project the original indices into the current bounded axis. Inserted and
 * copied positions have independent identities. */
export function originalSheetAxisPositions(sheet: SpreadsheetSheet, axis: SheetAxisEdit['axis'], count: number): Map<number, number> {
  const saved = sheet.metadata?.[metadataKey] as SheetAxisIdentityState | undefined
  const runs = (saved?.version === 1 ? saved[axis] : undefined) ?? [{ origin: 'original', first: 0, length: count }]
  const positions = new Map<number, number>()
  let start = 0
  for (const run of runs) {
    const end = Math.min(count, start + run.length)
    if (run.origin === 'original') {
      for (let position = start; position < end; position++) positions.set(run.first + position - start, position)
    }
    start = end
    if (start === count) break
  }
  return positions
}

/** Preserve row and column identities even when their cells are empty. One run
 * can represent the whole grid. Moved portions retain their origin offsets. */
export function transformSheetAxisIdentities(sheet: SpreadsheetSheet, edit: SheetAxisEdit): void {
  const limit = sheetAxisMaximum(edit.axis)
  const permutation = sheetAxisEditSegments(edit)
  if (permutation.length === 1 && permutation[0]?.start === 0 && permutation[0].end === limit - 1 && !permutation[0].offset) return
  const stored = sheet.metadata?.[metadataKey] as SheetAxisIdentityState | undefined
  const state: SheetAxisIdentityState = stored?.version === 1 ? stored : { version: 1 }
  const old = state[edit.axis] ?? [{ origin: 'original', first: 0, length: limit }]
  const spans: Array<{ at: number; run: AxisIdentityRun }> = []
  let position = 0
  for (const run of old) {
    if (typeof run.origin !== 'string' || !run.origin || !Number.isSafeInteger(run.first) || run.first < 0
      || !Number.isSafeInteger(run.length) || run.length <= 0 || run.first + run.length > limit || position + run.length > limit) {
      throw new RangeError('保存的工作表行列身份有无效区间。')
    }
    for (const segment of permutation) {
      const start = Math.max(position, segment.start)
      const end = Math.min(position + run.length - 1, segment.end, limit - 1 - segment.offset)
      if (start > end) continue
      spans.push({ at: start + segment.offset, run: { origin: run.origin, first: run.first + start - position, length: end - start + 1 } })
    }
    position += run.length
  }
  if (position !== limit) throw new RangeError('保存的工作表行列身份未覆盖网格。')
  spans.sort((a, b) => a.at - b.at)
  const next: AxisIdentityRun[] = []
  const append = (run: AxisIdentityRun) => {
    const last = next.at(-1)
    if (last && last.origin === run.origin && last.first + last.length === run.first) last.length += run.length
    else next.push(run)
  }
  position = 0
  for (const { at, run } of spans) {
    if (at > position) append({ origin: crypto.randomUUID(), first: 0, length: at - position })
    append(run)
    position = at + run.length
  }
  if (position < limit) append({ origin: crypto.randomUUID(), first: 0, length: limit - position })
  sheet.metadata = { ...sheet.metadata, [metadataKey]: { ...state, [edit.axis]: next } }
}
