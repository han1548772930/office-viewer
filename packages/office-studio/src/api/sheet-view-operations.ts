import type { Disposable } from './events.ts'
import { FOffice } from './facade.ts'
import type { OfficeStudio } from './office-studio.ts'
import { SHEET_CROSSHAIR_OPERATIONS } from '../features/sheet-crosshair/crosshair-highlight.ts'
import { SHEET_ZOOM_COMMANDS } from '../domain/sheet-zoom.ts'

export function registerSheetViewOperations(api: OfficeStudio): Disposable {
  const registrations = Object.values(SHEET_CROSSHAIR_OPERATIONS).map(id => api.registerCommand<{ value?: unknown } | undefined, boolean>(id, input => {
    const changed = api.runSheetCrosshairOperation(id, input?.value)
    if (changed && !api.isDisposed && id !== SHEET_CROSSHAIR_OPERATIONS.setColor && api.editor.state.activeKind === 'workbook') {
      const active = FOffice.newAPI(api).getActiveSheet(), { enabled } = api.getSheetCrosshairState()
      if (active) api.publishObserverEvent('CrosshairHighlightEnabledChanged', () => ({ ...active, enabled }))
    }
    return changed
  }))
  for (const id of Object.values(SHEET_ZOOM_COMMANDS)) {
    registrations.push(api.registerCommand<{ unitId?: string; subUnitId?: string; value?: number; zoomRatio?: number; zoomToFit?: boolean | 0 | 1; delta?: number; reset?: boolean } | undefined, boolean>(id, input => {
      if (!input) return false
      const unitId = input.unitId ?? api.activeWorkbookId
      const sheetId = input.subUnitId ?? api.getWorkbookModel(unitId)?.activeSheetId
      if (!sheetId || id !== SHEET_ZOOM_COMMANDS.operation && api.isWorksheetZoomBlocked(unitId)) return false
      const value = id === SHEET_ZOOM_COMMANDS.fromToolbar ? (input.value ?? NaN) / 100
        : id === SHEET_ZOOM_COMMANDS.change ? input.reset ? 1 : Math.round((api.getWorksheetZoomRatio(unitId, sheetId) + (input.delta ?? NaN)) * 100) / 100
          : input.zoomRatio
      return typeof value === 'number' && Number.isFinite(value) && api.setWorksheetZoomRatio(unitId, sheetId, value,
        id === SHEET_ZOOM_COMMANDS.operation && (input.zoomToFit === true || input.zoomToFit === 1))
    }))
  }
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
