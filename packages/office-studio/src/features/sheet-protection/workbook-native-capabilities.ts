import type { WorkbookModel } from '../../domain/model.ts'
import { normalizeNativeWorkbookProtection, type NativeWorkbookProtection } from '../../domain/workbook-native-protection.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { normalizeNativeWorkbookViews } from '../../domain/workbook-views.ts'

const transitions = new WeakMap<WorkbookModel, { before: string; after: string }>()
const signature = (value: NativeWorkbookProtection | undefined) => JSON.stringify(value ?? null)
export function authorizeNativeWorkbookProtection(candidate: WorkbookModel, before: NativeWorkbookProtection | undefined): void {
  transitions.set(candidate, { before: signature(before), after: signature(candidate.nativeProtection) })
}
export function canNativeWorkbookStructure(workbook: { nativeProtection?: NativeWorkbookProtection | null }): boolean {
  return workbook.nativeProtection?.flags.structure !== true
}
export function assertNativeWorkbookStructure(before: WorkbookModel, after: WorkbookModel, historyProtection = false): void {
  if (before.nativeProtection?.flags.revisions
    && !equivalentModelData(before.metadata?.nativeWorkbookRevisions, after.metadata?.nativeWorkbookRevisions)) {
    throw new Error('工作簿修订已保护，请先撤销修订保护。')
  }
  if (after.metadata?.nativeWorkbookViews !== undefined) normalizeNativeWorkbookViews(after.metadata.nativeWorkbookViews)
  if (before.nativeProtection?.flags.windows === true
    && !equivalentModelData(before.metadata?.nativeWorkbookViews, after.metadata?.nativeWorkbookViews)) {
    throw new Error('工作簿窗口已保护，请先撤销窗口保护再修改窗口布局。')
  }
  if (after.nativeProtection !== undefined) normalizeNativeWorkbookProtection(after.nativeProtection)
  if (!equivalentModelData(before.nativeProtection, after.nativeProtection)) {
    const grant = transitions.get(after)
    if (!historyProtection && (!grant || grant.before !== signature(before.nativeProtection) || grant.after !== signature(after.nativeProtection))) {
      throw new Error('请使用工作簿保护命令修改原生保护，并验证现有密码。')
    }
  }
  if (canNativeWorkbookStructure(before)) return
  if (!equivalentModelData(before.externalLinks, after.externalLinks)) throw new Error('工作簿结构已保护，不能修改外部链接。')
  const structure = (model: WorkbookModel) => model.sheets.map(sheet => ({ id: sheet.id, name: sheet.name,
    visible: sheet.visible !== false, hiddenState: sheet.metadata?.hiddenState === 2 || sheet.metadata?.hiddenState === 'veryHidden' ? 2
      : sheet.visible === false || sheet.metadata?.hiddenState === 1 || sheet.metadata?.hiddenState === 'hidden' ? 1 : 0,
    chartSheet: !!sheet.metadata?.officeChartSheet, isWorksheet: sheet.metadata?.isWorksheet !== false }))
  if (!equivalentModelData(structure(before), structure(after))) throw new Error('工作簿结构已保护，不能增删、重命名、移动或隐藏工作表。')
}
