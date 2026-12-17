import type { SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { SheetPrintSheetSettings } from '../../domain/sheet-print.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { SheetAxes, mapSheetAxisIndex, transformSheetAxisRange, transformSheetAxisReferenceInterval, type SheetAxisEdit } from '../../domain/sheet-axis-structure.ts'
import { normalizeSheetPrintSettings } from './sheet-print-model.ts'

const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const reserved = new Set(['_xlnm.print_area', '_xlnm.print_titles'])
function withoutNativePrint(metadata: Record<string, unknown> | undefined): Record<string, unknown> | undefined {
  if (!metadata) return undefined
  const result = { ...metadata }; delete result.printOfficeSource
  for (const key of ['definedNames', 'localDefinedNames']) if (Array.isArray(result[key])) result[key] = result[key].filter(entry => !record(entry)
    || typeof entry.name !== 'string' || !reserved.has(entry.name.toLowerCase()))
  return result
}
/** Explicit author reset clears the native printing owner too. It creates no
 * parallel history; callers include this in their existing workbook candidate. */
export function resetWorkbookPrintSettings(workbook: WorkbookModel): void {
  delete workbook.printSettings
  workbook.metadata = withoutNativePrint(workbook.metadata)
  workbook.sheets = workbook.sheets.map(sheet => ({ ...sheet, metadata: withoutNativePrint(sheet.metadata) }))
}
export function removeWorksheetPrintSettings(workbook: WorkbookModel, sheetId: string): void {
  if (!workbook.printSettings) return
  const settings = normalizeSheetPrintSettings(workbook.printSettings)
  if (settings.sheets) delete settings.sheets[sheetId]
  settings.layout.subUnitIds = settings.layout.subUnitIds.filter(target => (typeof target === 'string' ? target : target.id) !== sheetId)
  workbook.printSettings = normalizeSheetPrintSettings(settings)
}
export function copyWorksheetPrintSettings(original: WorkbookModel, candidate: WorkbookModel, sourceId: string, targetId: string): void {
  const local = original.printSettings?.sheets?.[sourceId]
  if (!local || !candidate.printSettings) return
  const settings = normalizeSheetPrintSettings(candidate.printSettings)
  settings.sheets = { ...settings.sheets, [targetId]: cloneModel(local) }
  candidate.printSettings = normalizeSheetPrintSettings(settings)
}
function localAxis(settings: SheetPrintSheetSettings, edit: SheetAxisEdit): SheetPrintSheetSettings {
  const result = cloneModel(settings)
  if (settings.printAreas) result.printAreas = settings.printAreas.flatMap(range => transformSheetAxisRange(range, edit))
  const repeat = edit.axis === SheetAxes.Row ? 'repeatRows' : 'repeatColumns', breaks = edit.axis === SheetAxes.Row ? 'rowBreaks' : 'columnBreaks'
  if (settings[repeat]) {
    const interval = transformSheetAxisReferenceInterval(settings[repeat]!, edit)
    if (interval) result[repeat] = interval; else delete result[repeat]
  }
  if (settings[breaks]) result[breaks] = [...new Set(settings[breaks]!.flatMap(index => {
    const mapped = mapSheetAxisIndex(index, edit); return mapped === undefined || mapped === 0 ? [] : [mapped]
  }))].sort((a, b) => a - b)
  return result
}
export function transformWorkbookPrintAxisResources(candidate: WorkbookModel, original: WorkbookModel, targetId: string, edit: SheetAxisEdit): void {
  if (!original.printSettings) return
  const settings = normalizeSheetPrintSettings(original.printSettings), local = settings.sheets?.[targetId]
  if (local) settings.sheets![targetId] = localAxis(local, edit)
  settings.layout.subUnitIds = settings.layout.subUnitIds.flatMap(target => typeof target === 'string' || target.id !== targetId ? [target]
    : transformSheetAxisRange(target.range, edit).map(range => ({ ...target, range })))
  candidate.printSettings = normalizeSheetPrintSettings(settings)
  const target = candidate.sheets.find(sheet => sheet.id === targetId), source = target?.metadata?.printOfficeSource
  if (target && record(source) && Array.isArray(source.unresolved) && source.unresolved.length) {
    const baseline = source.diagnosticBaseline ?? source.baseline
    if (record(baseline)) {
      const { layout, render, ...local } = baseline
      const checked = normalizeSheetPrintSettings({ version: 1, layout, render, sheets: { source: local } })
      // Automatic structure edits do not constitute an explicit supported
      // replacement of an unresolved native print field. Preserve that guard,
      // independently of the baseline needed to regenerate native coordinates.
      target.metadata = { ...target.metadata, printOfficeSource: { ...source, diagnosticBaseline: {
        ...localAxis(checked.sheets!.source!, edit), layout: checked.layout, render: checked.render,
      } } }
    }
  }
}
/** Unknown native print formulas retain the common formula reference rules,
 * even while the browser cannot evaluate their complete print semantics. */
export function rewriteWorksheetNativePrintReferences(sheet: SpreadsheetSheet, rewrite: (formula: string) => string): void {
  const source = sheet.metadata?.printOfficeSource
  if (!record(source) || !record(source.native) || !record(source.native.definedNames)) return
  const names = Object.fromEntries(Object.entries(source.native.definedNames).map(([key, value]) => [key, typeof value === 'string' ? rewrite(value) : value]))
  sheet.metadata = { ...sheet.metadata, printOfficeSource: { ...source, native: { ...source.native, definedNames: names } } }
}
