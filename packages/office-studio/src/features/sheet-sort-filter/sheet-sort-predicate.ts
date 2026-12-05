import type { SheetSortPredicate } from '../../domain/model.ts'
import { sheetOpaqueColorHex } from '../sheet-workbench/sheet-colors.ts'

/** A level is unique by field, method and color, not just by field. */
export function normalizeSheetSortPredicate(value: unknown): SheetSortPredicate | undefined {
  if (value === undefined) return undefined
  if (!value || typeof value !== 'object' || Array.isArray(value) || !('kind' in value) || !('color' in value)) {
    throw new TypeError('排序依据无效。')
  }
  const { kind, color } = value
  if ((kind === 'cellColor' || kind === 'fontColor') && color === null) return { kind, color }
  const rgb = typeof color === 'string' ? sheetOpaqueColorHex(color) : undefined
  if (!rgb || kind !== 'cellColor' && kind !== 'fontColor') throw new TypeError('排序颜色无效。')
  return { kind, color: rgb }
}

export function sheetSortLevelKey(field: number | string, by?: SheetSortPredicate): string {
  return JSON.stringify([field, by?.kind ?? 'value', by?.color ?? null])
}
