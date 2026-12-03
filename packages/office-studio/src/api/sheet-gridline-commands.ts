import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'

export const SET_SHEET_GRIDLINES_COLOR_COMMAND = 'sheet.command.set-gridlines-color'
export const SET_SHEET_GRIDLINES_COMMAND = 'sheet.command.set-gridlines'
export const TOGGLE_SHEET_GRIDLINES_COMMAND = 'sheet.command.toggle-gridlines'

export function registerSheetGridlineCommands(api: OfficeStudio): Disposable {
  const commands = [SET_SHEET_GRIDLINES_COLOR_COMMAND, SET_SHEET_GRIDLINES_COMMAND, TOGGLE_SHEET_GRIDLINES_COMMAND] as const
  const registrations = commands.map(id => api.registerCommand<unknown, boolean>(id, raw => {
    if (raw !== undefined && (!raw || typeof raw !== 'object' || Array.isArray(raw))) throw new TypeError('Invalid gridlines command input')
    const input = (raw ?? {}) as { unitId?: unknown; subUnitId?: unknown; sheetId?: unknown; hidden?: unknown; color?: unknown; showGridlines?: unknown }
    for (const target of [input.unitId, input.subUnitId, input.sheetId]) {
      if (target !== undefined && (typeof target !== 'string' || !target.trim())) throw new TypeError('Invalid gridlines command target')
    }
    if (input.sheetId !== undefined && input.subUnitId !== undefined && input.sheetId !== input.subUnitId) return false
    const unitId = (input.unitId as string | undefined) ?? api.activeWorkbookId
    const workbook = api.getWorkbookModel(unitId)
    const sheetId = ((input.subUnitId ?? input.sheetId) as string | undefined) ?? workbook?.activeSheetId
    const current = workbook?.sheets.find(sheet => sheet.id === sheetId)
    if (!current || !sheetId) return false
    api.assertCanEditWorksheet(unitId, sheetId)
    if (id === SET_SHEET_GRIDLINES_COLOR_COMMAND) {
      const color = input.color ?? undefined
      if (color !== undefined && (typeof color !== 'string' || !color.trim() || color.length > 256
        || /[\u0000-\u001f]/.test(color) || globalThis.CSS && !globalThis.CSS.supports('color', color))) {
        throw new TypeError('Invalid worksheet gridlines color')
      }
      if (current.gridlinesColor === color) return false
      return api.commitWorkbook(unitId, 'Set worksheet gridlines color', model => {
        const sheet = model.sheets.find(candidate => candidate.id === sheetId)!
        if (color === undefined) delete sheet.gridlinesColor
        else sheet.gridlinesColor = color
      }, { recalculate: false })
    }
    if (id === SET_SHEET_GRIDLINES_COMMAND && typeof input.hidden !== 'boolean') throw new TypeError('Expected a gridlines visibility flag')
    const visibility = input.showGridlines
    if (id === TOGGLE_SHEET_GRIDLINES_COMMAND && visibility !== undefined && visibility !== 0 && visibility !== 1
      && typeof visibility !== 'boolean') throw new TypeError('Invalid gridlines visibility flag')
    const show = id === SET_SHEET_GRIDLINES_COMMAND ? !input.hidden
      : visibility === undefined ? current.showGridlines === false : visibility === 1 || visibility === true
    if (current.showGridlines === show) return false
    return api.commitWorkbook(unitId, 'Set worksheet gridlines visibility', model => {
      model.sheets.find(sheet => sheet.id === sheetId)!.showGridlines = show
    }, { recalculate: false })
  }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
