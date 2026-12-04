import type { CellRange, SheetDataValidationRule } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { assertSheetCommandRanges, sheetRangesIntersect, subtractSheetCommandRange } from '../sheet-workbench/sheet-range-command.ts'
import { formulaRelativeReferenceSignature } from '../formula/formula-references.ts'
import { reanchorSheetDataValidationRule, sheetValidationFormulaAnchor, sheetValidationUsesRelativeAnchor } from './validation-formulas.ts'

export interface SheetValidationSelection {
  kind: 'empty' | 'uniform' | 'partial' | 'mixed'
  ranges: CellRange[]
  rule?: SheetDataValidationRule
}
/** Same effective settings, ignoring identity/coverage. Native source extensions
 * remain part of the signature so merging cannot discard different provenance. */
export function sheetValidationSettingsSignature(rule: SheetDataValidationRule): string {
  const anchor = sheetValidationFormulaAnchor(rule), relative = sheetValidationUsesRelativeAnchor(rule)
  const formula = (value: string | undefined) => relative && anchor && value
    ? formulaRelativeReferenceSignature(value, anchor.row, anchor.col) : value ?? ''
  const { id: _id, ranges: _ranges, formulaAnchor: _anchor, ...settings } = rule
  return JSON.stringify({ ...settings, formula1: formula(rule.formula1), formula2: formula(rule.formula2),
    ...(!relative && [rule.formula1, rule.formula2].some(value => value?.trim().startsWith('=')) ? { formulaAnchor: anchor } : {}),
    allowBlank: rule.allowBlank ?? true, showDropDown: rule.showDropDown ?? true,
    showErrorMessage: rule.showErrorMessage ?? true, showInputMessage: rule.showInputMessage ?? false,
    errorStyle: rule.errorStyle ?? 'stop', renderMode: rule.renderMode ?? 'arrow',
    error: rule.error ?? '', errorTitle: rule.errorTitle ?? '', prompt: rule.prompt ?? '', promptTitle: rule.promptTitle ?? '' },
  (_key, value) => value && typeof value === 'object' && !Array.isArray(value)
    ? Object.fromEntries(Object.entries(value).sort(([left], [right]) => left.localeCompare(right))) : value)
}
export function matchingSheetValidationRules(rules: readonly SheetDataValidationRule[], source: SheetDataValidationRule): SheetDataValidationRule[] {
  const signature = sheetValidationSettingsSignature(source)
  return rules.filter(rule => sheetValidationSettingsSignature(rule) === signature)
}
/** Rectangle subtraction handles whole rows/columns without cell expansion. */
export function inspectSheetValidationSelection(rules: readonly SheetDataValidationRule[], selected: readonly CellRange[]): SheetValidationSelection {
  assertSheetCommandRanges(selected)
  if (!selected.length || selected.length > 4096) throw new RangeError('请选择有效的数据验证区域。')
  const ranges = selected.map(range => ({ ...range })), intersecting = rules.filter(rule => rule.ranges.some(range => ranges.some(target => sheetRangesIntersect(range, target))))
  if (!intersecting.length) return { kind: 'empty', ranges }
  if (new Set(intersecting.map(sheetValidationSettingsSignature)).size > 1) return { kind: 'mixed', ranges }
  let uncovered = ranges
  for (const rule of intersecting) for (const cut of rule.ranges) {
    uncovered = uncovered.flatMap(range => subtractSheetCommandRange(range, cut))
    if (uncovered.length > 65_536) throw new RangeError('数据验证选区分片超过预算。')
  }
  return { kind: uncovered.length ? 'partial' : 'uniform', ranges, rule: cloneModel(intersecting[0]!) }
}
export function sheetValidationSelectionDraft(selection: SheetValidationSelection, extend = true): SheetDataValidationRule | undefined {
  if (!selection.rule || !extend) return undefined
  // The set command clips the original coverage and retains its untouched
  // remainder. Retaining identity also validates unchanged imported settings
  // against their actual source instead of treating them as newly authored.
  return reanchorSheetDataValidationRule(selection.rule, selection.ranges)
}
