import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { SheetRemoveDuplicatesCommandInput } from './sheet-remove-duplicates-commands.ts'

export const OPEN_SHEET_REMOVE_DUPLICATES_OPERATION = 'sheet.operation.open-remove-duplicates'
export interface SheetRemoveDuplicatesEditor { open(input: SheetRemoveDuplicatesCommandInput): boolean; release(): void }
const editors = new WeakMap<OfficeStudio, Map<string, SheetRemoveDuplicatesEditor[]>>()
export function registerSheetRemoveDuplicatesEditor(api: OfficeStudio, unitId: string, editor: SheetRemoveDuplicatesEditor): Disposable {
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
export function openSheetRemoveDuplicatesEditor(api: OfficeStudio, unitId: string, input: SheetRemoveDuplicatesCommandInput): boolean {
  return editors.get(api)?.get(unitId)?.at(-1)?.open(input) ?? false
}
export function disposeSheetRemoveDuplicatesEditors(api: OfficeStudio): void {
  const units = editors.get(api); editors.delete(api)
  for (const owners of units?.values() ?? []) for (const editor of owners) editor.release()
}
