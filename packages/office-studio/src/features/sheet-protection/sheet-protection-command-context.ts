import type { OfficeStudio, WorkbookCommitOptions } from '../../api/office-studio'
import { workbookCommandGuard } from '../../api/workbook-command-guards'
import type { WorkbookModel } from '../../domain/model'
import { equivalentModelData } from '../../platform/commands/model-equivalence'
import { captureSheetProtectionDirectory } from './sheet-protection-directory.ts'
import { validateProtectionGrants, type protectionCandidates } from './sheet-protection-members.ts'
import type { SheetProtectionRule } from './sheet-protection-replacement.ts'

export interface SheetProtectionCommandTarget {
  unitId: string
  sheetId: string
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedPermissionGeneration?: number
  expectedUserId?: string
}

/** Runtime host guards stay outside serializable protection command DTOs. */
export function sheetProtectionCommandContext(api: OfficeStudio, input: SheetProtectionCommandTarget): WorkbookCommitOptions {
  const user = input.expectedUserId ?? api.currentUserId, guard = workbookCommandGuard(input)
  const generation = input.expectedPermissionGeneration ?? api.getWorkbookProtectionPermissionGeneration(input.unitId)
  const assertCurrent = (): void => {
    guard?.()
    if (api.getWorkbookProtectionPermissionGeneration(input.unitId) !== generation) throw new Error('保护权限已变化，请重新打开面板。')
    if (api.currentUserId !== user) throw new Error('保护规则编辑用户已改变，请重新打开面板。')
  }
  assertCurrent()
  return { expectedRevision: input.expectedRevision, expectedHistoryGeneration: input.expectedHistoryGeneration, assertCurrent }
}

/** Generic mutations and history use the explicit commands' capabilities. */
export function assertWorkbookProtectionCapabilityChanges(api: OfficeStudio, before: WorkbookModel, after: WorkbookModel): void {
  let candidates: ReturnType<typeof protectionCandidates> | undefined
  const verify = (oldRule: SheetProtectionRule | undefined, rule?: SheetProtectionRule) => {
    if (rule?.editState !== 'designedUserCanEdit') return
    const previous = oldRule?.editState === 'designedUserCanEdit' ? oldRule.allowedUserIds : []
    const original = new Set(previous)
    if (rule.allowedUserIds.every(id => original.has(id))) return
    const directory = captureSheetProtectionDirectory(api, before.id!)
    if (directory.connected) validateProtectionGrants(previous, rule.allowedUserIds, candidates ??= directory.candidates())
  }
  for (const sheetId of new Set([...before.sheets, ...after.sheets].map(sheet => sheet.id))) {
    const previous = before.sheets.find(sheet => sheet.id === sheetId), next = after.sheets.find(sheet => sheet.id === sheetId)
    // A newly restored sheet may not exist in the current workbook yet.
    const existingId = previous && next ? sheetId : undefined
    const oldRules = new Map((previous?.rangeProtectionRules ?? []).map(rule => [rule.id, rule]))
    const newRules = new Map((next?.rangeProtectionRules ?? []).map(rule => [rule.id, rule]))
    for (const [id, rule] of newRules) {
      if (equivalentModelData(oldRules.get(id), rule)) continue
      if (oldRules.has(id)) api.assertCanManageProtection(before.id!, existingId)
      else api.assertCanCreateProtection(before.id!, existingId)
      verify(oldRules.get(id), rule)
    }
    for (const id of oldRules.keys()) if (!newRules.has(id)) api.assertCanManageProtection(before.id!, existingId)
    if (!equivalentModelData(previous?.worksheetProtection, next?.worksheetProtection)) {
      if (previous?.worksheetProtection) api.assertCanManageProtection(before.id!, existingId)
      else if (next?.worksheetProtection) api.assertCanCreateProtection(before.id!, existingId)
      verify(previous?.worksheetProtection, next?.worksheetProtection)
    }
  }
}

/** Undo/redo can change protection only with the corresponding live capability.
 * Geometry-only operations have their own checked transaction receipt. */
export function assertNativeProtectionHistoryAccess(api: OfficeStudio, before: WorkbookModel, after: WorkbookModel, nativeGeometry = false): void {
  const unitId = before.id!
  const oldWorkbook = before.nativeProtection?.flags
  if (!equivalentModelData(before.nativeProtection, after.nativeProtection)) {
    if (oldWorkbook?.structure || oldWorkbook?.windows || oldWorkbook?.revisions) api.assertCanManageProtection(unitId)
    else api.assertCanCreateProtection(unitId)
  }
  for (const previous of before.sheets) {
    const next = after.sheets.find(sheet => sheet.id === previous.id)
    if (!next) continue
    if (!equivalentModelData(previous.nativeProtection, next.nativeProtection)) {
      if (previous.nativeProtection?.flags.sheet) api.assertCanManageProtection(unitId, previous.id)
      else api.assertCanCreateProtection(unitId, previous.id)
    }
    if (!nativeGeometry && !equivalentModelData(previous.nativeEditableRanges ?? [], next.nativeEditableRanges ?? [])) {
      if (previous.nativeEditableRanges?.length) api.assertCanManageProtection(unitId, previous.id)
      else api.assertCanCreateProtection(unitId, previous.id)
    }
  }
}
