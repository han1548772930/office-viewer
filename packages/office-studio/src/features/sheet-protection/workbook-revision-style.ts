import type { CellStyle, SheetCellStylePatch } from '../../domain/model.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { composeSheetCellStyles } from '../sheet-workbench/sheet-style-inheritance.ts'

export interface RevisionStyleChange { property: string; before: string; after: string }

function comparableStyle(value: CellStyle) {
  const { metadata: _metadata, patternFill, protection, ...style } = value
  return { ...style, patternFill: patternFill ?? null, protection: { locked: protection?.locked ?? true, hidden: protection?.hidden ?? false } }
}
export function revisionStyleMatches(actual: CellStyle, expected: SheetCellStylePatch) {
  return equivalentModelData(comparableStyle(actual), comparableStyle(composeSheetCellStyles(expected)))
}

/** Only display recognized formatting fields. Never expose opaque native metadata in the review list. */
export function revisionStyleChanges(previous: SheetCellStylePatch, next: SheetCellStylePatch): RevisionStyleChange[] {
  const before = comparableStyle(composeSheetCellStyles(previous)), after = comparableStyle(composeSheetCellStyles(next))
  const changes: RevisionStyleChange[] = []
  function show(value: unknown): string {
    if (value == null) return '无'
    if (typeof value === 'boolean') return value ? '是' : '否'
    if (typeof value === 'object') return '已设置'
    return String(value)
  }
  function add(property: string, left: unknown, right: unknown) {
    if (equivalentModelData(left, right)) return
    const a = show(left), b = show(right)
    changes.push({ property, before: a, after: a === b ? '已更改' : b })
  }
  for (const key of ['family', 'size', 'bold', 'italic', 'underline', 'strike', 'color', 'script'] as const) add(`font.${key}`, before.font[key], after.font[key])
  for (const key of ['fill', 'patternFill', 'numberFormat', 'horizontal', 'vertical', 'wrap', 'wrapStrategy', 'border', 'rotation',
    'rotationVertical', 'indent', 'shrinkToFit'] as const) add(key, before[key], after[key])
  add('protection.locked', before.protection.locked, after.protection.locked)
  add('protection.hidden', before.protection.hidden, after.protection.hidden)
  return changes
}
