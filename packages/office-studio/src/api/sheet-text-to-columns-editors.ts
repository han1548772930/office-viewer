import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { SheetTextToColumnsCommandInput } from './sheet-text-to-columns-commands.ts'

export const OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION = 'sheet.operation.open-text-to-columns'
export interface SheetTextToColumnsEditor {
  open(input: SheetTextToColumnsCommandInput): boolean
  release(): void
}
const editors = new WeakMap<OfficeStudio, Map<string, SheetTextToColumnsEditor[]>>()
/** The most recently mounted owner handles its unit; releasing it restores the
 * previous owner without unregistering another instance's command. */
export function registerSheetTextToColumnsEditor(api: OfficeStudio, unitId: string, editor: SheetTextToColumnsEditor): Disposable {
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
export function openSheetTextToColumnsEditor(api: OfficeStudio, unitId: string, input: SheetTextToColumnsCommandInput): boolean {
  return editors.get(api)?.get(unitId)?.at(-1)?.open(input) ?? false
}
export function disposeSheetTextToColumnsEditors(api: OfficeStudio): void {
  const units = editors.get(api)
  editors.delete(api)
  for (const owners of units?.values() ?? []) for (const editor of owners) editor.release()
}
