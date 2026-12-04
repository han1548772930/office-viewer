import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import type { NativeSheetProtection } from '../../domain/sheet-native-protection.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { effectiveNativeEditableRanges, hasEditableRangePassword, nativeEditableRangeName, type NativeSheetEditableRange } from '../../domain/sheet-native-editable-ranges.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'

export type NativeEditableRangeAccess = (sheet: SpreadsheetSheet, range: NativeSheetEditableRange) => boolean
const contains = (range: CellRange, row: number, col: number) => row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol

export function nativeEditableRangeCandidates(sheet: Pick<SpreadsheetSheet, 'nativeEditableRanges'>, row: number, col: number): NativeSheetEditableRange[] {
  return effectiveNativeEditableRanges(sheet.nativeEditableRanges).filter(rule => rule.ranges.some(range => contains(range, row, col)))
}

export function nativeEditableRangePermits(rule: NativeSheetEditableRange): boolean {
  return !hasEditableRangePassword(rule) && !rule.securityDescriptors?.length
}

type RangeSheet = Pick<SpreadsheetSheet, 'id' | 'nativeEditableRanges'> & { nativeProtection?: NativeSheetProtection | null }

interface Grant {
  sheetId: string
  protection: SpreadsheetSheet['nativeProtection']
  rule: NativeSheetEditableRange
}

/** Per-engine, per-workbook and per-principal unlocks. Never serialized; not an ACL. */
export class NativeEditableRangeSessions {
  private principal?: string
  private readonly units = new Map<string, Map<string, Grant>>()

  private key(sheetId: string, name: string): string { return JSON.stringify([sheetId, nativeEditableRangeName(name)]) }

  setPrincipal(userId: string): void {
    if (this.principal !== userId) { this.units.clear(); this.principal = userId }
  }

  access(unitId: string, userId: string): NativeEditableRangeAccess {
    this.setPrincipal(userId)
    return (sheet, rule) => {
      if (this.principal !== userId) return false
      const grant = this.units.get(unitId)?.get(this.key(sheet.id, rule.name))
      return !!grant && this.matches(grant, sheet, rule)
    }
  }

  grant(unitId: string, userId: string, sheet: SpreadsheetSheet, rule: NativeSheetEditableRange): void {
    if (sheet.nativeProtection?.flags.sheet !== true) return
    this.setPrincipal(userId)
    const unit = this.units.get(unitId) ?? new Map<string, Grant>()
    unit.set(this.key(sheet.id, rule.name), { sheetId: sheet.id, protection: cloneModel(sheet.nativeProtection), rule: cloneModel(rule) })
    this.units.set(unitId, unit)
  }

  reconcile(unitId: string, workbook: { sheets: readonly RangeSheet[] }): void {
    const unit = this.units.get(unitId)
    if (!unit) return
    for (const [key, grant] of unit) {
      const sheet = workbook.sheets.find(item => item.id === grant.sheetId)
      const rule = effectiveNativeEditableRanges(sheet?.nativeEditableRanges)
        .find(item => nativeEditableRangeName(item.name) === nativeEditableRangeName(grant.rule.name))
      if (!sheet || !rule || !this.matches(grant, sheet, rule)) unit.delete(key)
    }
    if (!unit.size) this.units.delete(unitId)
  }

  clear(unitId?: string): void { if (unitId === undefined) this.units.clear(); else this.units.delete(unitId) }

  private matches(grant: Grant, sheet: RangeSheet, rule: NativeSheetEditableRange): boolean {
    return sheet.nativeProtection?.flags.sheet === true && equivalentModelData(grant.protection, sheet.nativeProtection)
      && equivalentModelData(grant.rule, rule)
  }
}
