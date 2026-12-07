import { watch } from 'vue'
import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { officePluginsFor } from './office-plugins.ts'
import { OFFICE_PLATFORM_SERVICES } from './office-platform-services.ts'
import { bindSheetExternalFormulaPicks, prepareSheetExternalFormulaInput } from './sheet-formula-external-references.ts'
import type { WorkbookModel } from '../domain/model.ts'
import { ComputeError } from '../compute/errors.ts'
import { yieldFormulaHost } from '../compute/formula-workbook-codec.ts'
import { canNativeCellEdit } from '../features/sheet-protection/sheet-native-capabilities.ts'
import type { SheetExternalFormulaRange } from '../features/sheet-workbench/sheet-formula-external-reference.ts'
import type { SheetFunctionPreviewContext } from '../features/sheet-workbench/sheet-function-preview.ts'
import { workbookFormulaClock } from '../features/formula/workbook-formula-clock.ts'
import { hasFormulaExternalSheetId } from '../features/formula/formula-external-sources.ts'

export interface SheetFunctionPreviewTarget {
  unitId: string
  sheetId: string
  row: number
  column: number
  modelRevision: number
  userId: string
  model: WorkbookModel
  historyOwner: object
  historyGeneration: number
}

/** The wizard reuses author data and guarded caches in an isolated compute
 * candidate. Its lifetime cannot outlive the author target or source grants. */
export function captureSheetFunctionPreviewContext(studio: OfficeStudio, target: SheetFunctionPreviewTarget,
  references: readonly SheetExternalFormulaRange[], checkCurrent: () => void): SheetFunctionPreviewContext {
  if (!Number.isSafeInteger(target.row) || !Number.isSafeInteger(target.column) || target.row < 0 || target.row >= 1_048_576
    || target.column < 0 || target.column >= 16_384 || !Number.isSafeInteger(target.modelRevision) || target.modelRevision < 0) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '函数预览目标坐标或版本无效')
  }
  const workbook = target.model, history = studio.editor.history.captureSavepoint(target.unitId), region = studio.regionalSettings.region.value
  const registry = officePluginsFor(studio.authority), workerKey = OFFICE_PLATFORM_SERVICES.computeWorker, workerOwner = registry.serviceOwner(workerKey)
  const protectionGeneration = studio.getWorkbookProtectionPermissionGeneration(target.unitId), picks = [...references]
  const callbacks = new Set<() => void>(), subscriptions: Disposable[] = [], sourceChecks: Array<() => void> = []
  let invalidated = false, disposed = false, preparedWorkbook = workbook
  const invalidate = () => {
    if (invalidated || disposed) return
    invalidated = true
    for (const callback of [...callbacks]) callback()
  }
  const assertIdentity = () => {
    if (invalidated || disposed || studio.isDisposed || studio.currentUserId !== target.userId || studio.regionalSettings.region.value !== region
      || studio.getWorkbookModel(target.unitId) !== workbook || studio.getWorkbookRevision(target.unitId) !== target.modelRevision
      || studio.editor.history.units[target.unitId] !== target.historyOwner
      || studio.editor.history.captureSavepoint(target.unitId).generation !== target.historyGeneration
      || studio.editor.history.captureSavepoint(target.unitId).revision !== history.revision || registry.serviceOwner(workerKey) !== workerOwner) {
      throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览目标、历史、身份或计算服务已改变')
    }
  }
  const assertCurrent = () => {
    assertIdentity(); checkCurrent()
    const generation = studio.getWorkbookProtectionPermissionGeneration(target.unitId)
    assertIdentity()
    studio.assertContentReadAllowed(target.unitId); studio.assertContentEditAllowed(target.unitId)
    studio.assertCanViewWorksheet(target.unitId, target.sheetId); studio.assertCanEditWorksheet(target.unitId, target.sheetId)
    const range = { startRow: target.row, endRow: target.row, startCol: target.column, endCol: target.column }
    studio.assertCanViewRange(target.unitId, target.sheetId, range); studio.assertCanEditRange(target.unitId, target.sheetId, range)
    const sheet = workbook.sheets.find(sheet => sheet.id === target.sheetId)
    if (!sheet || target.row >= (sheet.rowCount ?? 1_048_576) || target.column >= (sheet.columnCount ?? 16_384)
      || !canNativeCellEdit(workbook, sheet, target.row, target.column, studio.nativeEditableRangeAccess(target.unitId))) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '函数预览目标单元格不可编辑')
    }
    for (const check of sourceChecks) check()
    const currentGeneration = studio.getWorkbookProtectionPermissionGeneration(target.unitId)
    assertIdentity(); checkCurrent(); assertIdentity()
    if (generation !== protectionGeneration || currentGeneration !== protectionGeneration) throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览权限已改变')
  }
  const dispose = () => {
    if (disposed) return
    disposed = true
    for (const subscription of subscriptions) subscription.dispose()
    subscriptions.length = 0; callbacks.clear(); sourceChecks.length = 0
  }
  try {
    assertCurrent()
    const customFunctions = studio.getFormulaCustomFunctions()
    subscriptions.push(customFunctions.onInvalidated(invalidate),
      { dispose: watch(() => studio.currentUserId, invalidate, { flush: 'sync' }) },
      { dispose: watch(() => studio.regionalSettings.region.value, invalidate, { flush: 'sync' }) },
      studio.events.addEvent('ContentChanged', event => { if (event.kind === 'workbook' && event.unitId === target.unitId) invalidate() }),
      studio.events.addEvent('ContentReadPermissionChanged', event => { if (event.unitId === target.unitId) invalidate() }),
      studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === target.unitId) invalidate() }),
      studio.events.addEvent('WorkbookOutputPermissionsChanged', event => { if (event.workbookId === target.unitId) invalidate() }),
      studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') invalidate() }),
      registry.onServiceChanged(workerKey, () => { if (registry.serviceOwner(workerKey) !== workerOwner) invalidate() }))
    assertCurrent()
    return { documentId: target.unitId, modelRevision: target.modelRevision, owner: target.historyOwner, sheetId: target.sheetId,
      row: target.row, column: target.column, userId: target.userId, region, clock: workbookFormulaClock(workbook), customFunctions,
      assertCurrent, dispose, onInvalidated: callback => {
        callbacks.add(callback)
        if (invalidated || disposed) callback()
        return { dispose: () => callbacks.delete(callback) }
      },
      canReadRange: (sheet, range) => {
        try {
          assertCurrent()
          // External cache projections have resolver-only sheet IDs. Their
          // authority is the guarded catalog, never a fabricated Studio sheet.
          if (!hasFormulaExternalSheetId(preparedWorkbook, sheet.id)) studio.assertCanViewRange(target.unitId, sheet.id, range)
          assertCurrent(); return true
        } catch { return false }
      },
      prepareExpressions: async (formulas, check) => {
        let candidate = workbook
        const canonical: string[] = []
        for (const [index, formula] of formulas.entries()) {
          check(); assertCurrent()
          const input = bindSheetExternalFormulaPicks({ unitId: target.unitId, sheetId: target.sheetId,
            row: target.row, column: target.column, input: formula }, picks)
          const external = prepareSheetExternalFormulaInput(studio, input, input, candidate)
          if (external) {
            candidate = { ...candidate, externalLinks: external.catalog }
            preparedWorkbook = candidate
            sourceChecks.push(external.assertCurrent); subscriptions.push(external.onInvalidated(invalidate))
          }
          canonical.push(external?.formula ?? formula)
          if (index % 16 === 0) { await yieldFormulaHost(); check(); assertCurrent() }
        }
        check(); assertCurrent()
        return { workbook: candidate, formulas: canonical }
      } }
  } catch (error) { dispose(); throw error }
}
