import type { Disposable } from './events.ts'
import { FOffice } from './facade.ts'
import type { OfficeStudio } from './office-studio.ts'
import { SHEET_CROSSHAIR_OPERATIONS } from '../features/sheet-crosshair/crosshair-highlight.ts'
import { normalizeSheetZoomRatio, SHEET_ZOOM_COMMANDS } from '../domain/sheet-zoom.ts'

type ZoomInput = { unitId?: string; subUnitId?: string; value?: number; zoomRatio?: number; zoomToFit?: boolean | 0 | 1; delta?: number; reset?: boolean }
const zoomIds: ReadonlySet<string> = new Set(Object.values(SHEET_ZOOM_COMMANDS))

export function captureSheetZoomTarget(api: OfficeStudio, command: string, raw: unknown) {
  if (!zoomIds.has(command) || !raw || typeof raw !== 'object') return undefined
  const input = raw as ZoomInput, user = api.currentUserId
  const unit = () => input.unitId ?? api.activeWorkbookId
  const unitId = unit(), book = api.getWorkbookModel(unitId), sheet = () => input.subUnitId ?? book?.activeSheetId
  const sheetId = sheet(), target = book?.sheets.find(item => item.id === sheetId)
  const params = () => [input.unitId, input.subUnitId, input.value, input.zoomRatio, input.zoomToFit, input.delta, input.reset]
  const before = params()
  return { unitId, assertCurrent() {
    if (api.isDisposed || user !== api.currentUserId || unit() !== unitId || book !== api.getWorkbookModel(unitId)
      || sheet() !== sheetId || book?.sheets.find(item => item.id === sheetId) !== target
      || params().some((value, index) => !Object.is(before[index], value))) throw new Error('缩放命令的目标工作表、用户或参数已改变。')
  } }
}

export function registerSheetViewOperations(api: OfficeStudio): Disposable {
  const registrations = Object.values(SHEET_CROSSHAIR_OPERATIONS).map(id => api.registerCommand<{ value?: unknown } | undefined, boolean>(id, input => {
    const changed = api.runSheetCrosshairOperation(id, input?.value)
    if (changed && !api.isDisposed && id !== SHEET_CROSSHAIR_OPERATIONS.setColor && api.editor.state.activeKind === 'workbook') {
      const active = FOffice.newAPI(api).getActiveSheet(), { enabled } = api.getSheetCrosshairState()
      if (active) api.publishObserverEvent('CrosshairHighlightEnabledChanged', () => ({ ...active, enabled }))
    }
    return changed
  }))
  // A direct operation can restore a view; an operation nested under a manual
  // command must still respect an editor opened by a BeforeCommandExecute hook.
  const manualOperations = new WeakSet<object>()
  for (const id of Object.values(SHEET_ZOOM_COMMANDS)) {
    registrations.push(api.registerCommand<ZoomInput | undefined, boolean>(id, input => {
      if (!input) return false
      const unitId = input.unitId ?? api.activeWorkbookId
      const sheetId = input.subUnitId ?? api.getWorkbookModel(unitId)?.activeSheetId
      if (!sheetId || (id !== SHEET_ZOOM_COMMANDS.operation || manualOperations.has(input)) && api.isWorksheetZoomBlocked(unitId)) return false
      if (id === SHEET_ZOOM_COMMANDS.fromToolbar) {
        if (typeof input.value !== 'number' || !Number.isFinite(input.value)) return false
        return api.executeCommandSync(SHEET_ZOOM_COMMANDS.set, { unitId, subUnitId: sheetId, zoomRatio: normalizeSheetZoomRatio(input.value / 100) })
      }
      const value = id === SHEET_ZOOM_COMMANDS.change ? input.reset ? 1 : Math.round((api.getWorksheetZoomRatio(unitId, sheetId) + (input.delta ?? NaN)) * 100) / 100 : input.zoomRatio
      if (typeof value !== 'number' || !Number.isFinite(value)) return false
      if (id === SHEET_ZOOM_COMMANDS.operation) return api.setWorksheetZoomRatio(unitId, sheetId, value, input.zoomToFit === true || input.zoomToFit === 1)
      const params = { unitId, subUnitId: sheetId, zoomRatio: id === SHEET_ZOOM_COMMANDS.change ? normalizeSheetZoomRatio(value) : value,
        ...(id === SHEET_ZOOM_COMMANDS.set && input.zoomToFit !== undefined ? { zoomToFit: input.zoomToFit } : {}) }
      manualOperations.add(params)
      try { return api.executeCommandSync(SHEET_ZOOM_COMMANDS.operation, params) }
      finally { manualOperations.delete(params) }
    }))
  }
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
