import type { SpreadsheetSheet } from '../../domain/model'
import { sheetAxisEditSegments, sheetAxisMaximum, type SheetAxisEdit } from '../../domain/sheet-axis-structure'

interface AxisIdentityRun { origin: string; first: number; length: number }
interface SheetAxisIdentityState { version: 1; row?: AxisIdentityRun[]; column?: AxisIdentityRun[] }
const metadataKey = 'officeAxisIdentity'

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
