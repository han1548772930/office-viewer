import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { SheetRangeCommandInput } from '../features/sheet-workbench/sheet-range-command.ts'

export const OPEN_SHEET_SOLVER_OPERATION = 'sheet.operation.open-solver'
export interface SheetSolverEditor { open(input: SheetRangeCommandInput): boolean; release(): void }
const editors = new WeakMap<OfficeStudio, Map<string, SheetSolverEditor[]>>()
export function registerSheetSolverEditor(api: OfficeStudio, unitId: string, editor: SheetSolverEditor): Disposable {
  let units = editors.get(api)
  if (!units) { units = new Map(); editors.set(api, units) }
  const owners = units.get(unitId) ?? []
  owners.push(editor); units.set(unitId, owners)
  let active = true
  return { dispose: () => {
    if (!active) return
    active = false
    const index = owners.indexOf(editor)
    if (index >= 0) owners.splice(index, 1)
    if (!owners.length) units?.delete(unitId)
    editor.release()
  } }
}
export function openSheetSolverEditor(api: OfficeStudio, unitId: string, input: SheetRangeCommandInput): boolean {
  return editors.get(api)?.get(unitId)?.at(-1)?.open(input) ?? false
}
export function disposeSheetSolverEditors(api: OfficeStudio): void {
  const units = editors.get(api); editors.delete(api)
  for (const owners of units?.values() ?? []) for (const editor of owners) editor.release()
}
