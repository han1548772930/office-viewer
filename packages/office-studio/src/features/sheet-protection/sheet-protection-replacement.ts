import type { SheetRangeProtectionRule, SheetWorksheetProtectionRule, SpreadsheetSheet } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import type { SheetProtectionCommandTarget } from './sheet-protection-command-context.ts'
import { removeSheetRangeProtectionRule, setSheetRangeProtectionRule, setWorksheetProtectionRule,
  validateSheetRangeProtectionRule, validateWorksheetProtectionRule } from './range-protection.ts'

export const SHEET_SET_PROTECTION_COMMAND = 'sheet.command.set-protection'
export type SheetProtectionRule = SheetRangeProtectionRule | SheetWorksheetProtectionRule
export interface SheetSetProtectionParams extends SheetProtectionCommandTarget {
  rule: SheetProtectionRule
  oldRule?: SheetProtectionRule
}

function worksheetRule(rule: SheetProtectionRule): rule is SheetWorksheetProtectionRule {
  if (!rule || typeof rule !== 'object' || ('ranges' in rule) === ('unitType' in rule)) {
    throw new TypeError('保护规则类型不明确。')
  }
  return 'unitType' in rule && rule.unitType === 'worksheet'
}

/** Stage the two collections together, including the member grants in the
 * destination rule. A failed validation cannot publish a half-conversion. */
export function replaceSheetProtection(sheet: SpreadsheetSheet, input: Pick<SheetSetProtectionParams, 'rule' | 'oldRule'>, userId: string): void {
  const { oldRule } = input
  const rule = worksheetRule(input.rule) ? validateWorksheetProtectionRule(input.rule) : validateSheetRangeProtectionRule(input.rule)
  const whole = worksheetRule(rule)
  const ranges = sheet.rangeProtectionRules ?? []
  const prior = oldRule && (worksheetRule(oldRule) ? sheet.worksheetProtection : ranges.find(item => item.id === oldRule.id))
  if (oldRule !== undefined && (!prior || !equivalentModelData(prior, oldRule))) throw new Error('原保护规则已变化，请重新打开设置。')
  if (rule.ownerUserId !== userId || prior && prior.ownerUserId !== userId) throw new Error('只有保护规则创建者可以修改该规则。')
  const sameType = prior && worksheetRule(prior) === whole
  if (sameType && (prior.id !== rule.id || prior.permissionId !== rule.permissionId)) throw new Error('编辑保护规则不能替换原规则或授权标识。')
  if ([...ranges, sheet.worksheetProtection].some(item => item && item !== prior && (item.id === rule.id || item.permissionId === rule.permissionId))) {
    throw new Error('工作表中已有相同的保护规则或授权标识。')
  }
  const candidate = { ...sheet }
  if (prior && !sameType) {
    if (worksheetRule(prior)) delete candidate.worksheetProtection
    else removeSheetRangeProtectionRule(candidate, prior.id, userId)
  }
  if (whole) {
    if (!sameType && (candidate.worksheetProtection || candidate.rangeProtectionRules?.length)) throw new Error('整表保护与已有保护规则冲突。')
    setWorksheetProtectionRule(candidate, cloneModel(rule))
  } else {
    if (rule.ranges.some(range => range.endRow >= (sheet.rowCount ?? 1048576) || range.endCol >= (sheet.columnCount ?? 16384))) {
      throw new RangeError('保护范围超出工作表。')
    }
    setSheetRangeProtectionRule(candidate, cloneModel(rule))
  }
  if (candidate.worksheetProtection) sheet.worksheetProtection = candidate.worksheetProtection
  else delete sheet.worksheetProtection
  if (candidate.rangeProtectionRules) sheet.rangeProtectionRules = candidate.rangeProtectionRules
  else delete sheet.rangeProtectionRules
}
