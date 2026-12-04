import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { SheetXmlImportInput } from './sheet-xml-import-commands.ts'

export interface SheetXmlImportEditor { open(input: SheetXmlImportInput): boolean; release(): void }
const editors = new WeakMap<OfficeStudio, Map<string, SheetXmlImportEditor[]>>()
export function registerSheetXmlImportEditor(api: OfficeStudio, unitId: string, editor: SheetXmlImportEditor): Disposable {
  let units = editors.get(api)
  if (!units) { units = new Map(); editors.set(api, units) }
  const owners = units.get(unitId) ?? []; owners.push(editor); units.set(unitId, owners)
  let active = true
  return { dispose: () => { if (!active) return; active = false
    const index = owners.indexOf(editor); if (index >= 0) owners.splice(index, 1)
    if (!owners.length) units?.delete(unitId)
    editor.release()
  } }
}
export function openSheetXmlImportEditor(api: OfficeStudio, input: SheetXmlImportInput): boolean { return editors.get(api)?.get(input.unitId)?.at(-1)?.open(input) ?? false }
export function disposeSheetXmlImportEditors(api: OfficeStudio): void {
  const units = editors.get(api); editors.delete(api)
  for (const owners of units?.values() ?? []) for (const editor of owners) editor.release()
}
