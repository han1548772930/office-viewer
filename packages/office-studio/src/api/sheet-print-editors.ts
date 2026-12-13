import type { OfficeStudio } from './office-studio.ts'
import type { SheetPrintAction, SheetPrintCommandInput } from '../features/sheet-print/sheet-print-commands.ts'
import type { CellRange } from '../domain/model.ts'
import type { SheetPrintSettings } from '../domain/sheet-print.ts'
import { sheetPrintSettingsForCommand } from '../features/sheet-print/sheet-print-commands.ts'
import { createSheetPrintSettings, normalizeSheetPrintSettings } from '../features/sheet-print/sheet-print-model.ts'

export interface SheetPrintScreenshotOptions { sheetId: string; range?: CellRange; includeHeaders?: boolean; presentationType?: 'image/png' | 'image/jpeg' | 'image/webp' }
export interface SheetPrintEditorHost {
  execute(action: SheetPrintAction, input: SheetPrintCommandInput): boolean | Promise<boolean>
  getScreenshot?(options: SheetPrintScreenshotOptions): string | false
  saveScreenshotToClipboard?(): Promise<boolean>
  dispose?(): void
}
const owners = new WeakMap<OfficeStudio, Map<string, SheetPrintEditorHost>>()
interface RuntimePreferences extends Pick<SheetPrintCommandInput, 'layoutConfig' | 'renderConfig'> { omitCustomPaper?: boolean; omitRenderWatermark?: boolean }
const runtime = new WeakMap<OfficeStudio, RuntimePreferences>()
const runtimeGeneration = new WeakMap<OfficeStudio, number>()
export function getSheetPrintRuntimeGeneration(api: OfficeStudio): number { return runtimeGeneration.get(api) ?? 0 }
/** Instance output preferences never mutate author data or the content history. */
export function getSheetPrintRuntimeSettings(api: OfficeStudio, unitId: string): SheetPrintSettings {
  const preferences = runtime.get(api), source = normalizeSheetPrintSettings(api.getWorkbookModel(unitId)?.printSettings ?? createSheetPrintSettings())
  if (preferences?.omitCustomPaper) { delete source.layout.pageSizeCustom; for (const local of Object.values(source.sheets ?? {})) if (local.layout) delete local.layout.pageSizeCustom }
  if (preferences?.omitRenderWatermark) { delete source.render.watermark; for (const local of Object.values(source.sheets ?? {})) if (local.render) delete local.render.watermark }
  return sheetPrintSettingsForCommand(source, { unitId, layoutConfig: preferences?.layoutConfig, renderConfig: preferences?.renderConfig }) ?? createSheetPrintSettings()
}
export function updateSheetPrintRuntimeSettings(api: OfficeStudio, unitId: string, input: SheetPrintCommandInput): SheetPrintSettings {
  const current = getSheetPrintRuntimeSettings(api, unitId), settings = sheetPrintSettingsForCommand(current, input) ?? createSheetPrintSettings()
  const previous = runtime.get(api), next: RuntimePreferences & { layoutConfig: Record<string, unknown>; renderConfig: Record<string, unknown> } = { ...previous, layoutConfig: { ...previous?.layoutConfig }, renderConfig: { ...previous?.renderConfig } }
  for (const key of Object.keys(input.layoutConfig ?? {})) next.layoutConfig[key] = settings.layout[key as keyof typeof settings.layout]
  for (const key of Object.keys(input.renderConfig ?? {})) next.renderConfig[key] = settings.render[key as keyof typeof settings.render]
  if (input.layoutConfig?.pageSizeCustom) next.omitCustomPaper = false
  if (input.renderConfig && Object.hasOwn(input.renderConfig, 'watermark')) next.omitRenderWatermark = false
  if (input.settings) {
    for (const key of new Set([...Object.keys(current.layout), ...Object.keys(settings.layout)]) as Set<keyof typeof settings.layout>) {
      if (JSON.stringify(settings.layout[key]) === JSON.stringify(current.layout[key])) continue
      if (settings.layout[key] === undefined) delete next.layoutConfig[key]; else next.layoutConfig[key] = settings.layout[key]
    }
    for (const key of new Set([...Object.keys(current.render), ...Object.keys(settings.render)]) as Set<keyof typeof settings.render>) {
      if (JSON.stringify(settings.render[key]) === JSON.stringify(current.render[key])) continue
      if (settings.render[key] === undefined) delete next.renderConfig[key]; else next.renderConfig[key] = settings.render[key]
    }
    if (settings.layout.pageSizeCustom === undefined && current.layout.pageSizeCustom !== undefined) next.omitCustomPaper = true
    else if (settings.layout.pageSizeCustom !== undefined) next.omitCustomPaper = false
    if (settings.render.watermark === undefined && current.render.watermark !== undefined) next.omitRenderWatermark = true
    else if (settings.render.watermark !== undefined) next.omitRenderWatermark = false
  }
  runtime.set(api, next)
  runtimeGeneration.set(api, getSheetPrintRuntimeGeneration(api) + 1)
  return normalizeSheetPrintSettings(settings)
}
export function bindSheetPrintEditor(api: OfficeStudio, unitId: string, host: SheetPrintEditorHost) {
  if (api.isDisposed || !api.getWorkbookModel(unitId)) throw new Error('打印工作簿已关闭。')
  const units = owners.get(api) ?? new Map<string, SheetPrintEditorHost>(), previous = units.get(unitId)
  owners.set(api, units)
  units.delete(unitId)
  if (previous && previous !== host) previous.dispose?.()
  if (api.isDisposed || !api.getWorkbookModel(unitId) || owners.get(api) !== units || units.has(unitId)) { host.dispose?.(); throw new Error('打印宿主在绑定期间已经替换或关闭。') }
  units.set(unitId, host)
  return { dispose() { if (units.get(unitId) === host) { units.delete(unitId); host.dispose?.() }; if (!units.size && owners.get(api) === units) owners.delete(api) } }
}
export function requestSheetPrintAction(api: OfficeStudio, unitId: string, action: SheetPrintAction, input: SheetPrintCommandInput): boolean | Promise<boolean> {
  return !api.isDisposed && (owners.get(api)?.get(unitId)?.execute(action, input) ?? false)
}
export function refreshSheetPrintRuntimeEditors(api: OfficeStudio, sourceUnitId: string, input: SheetPrintCommandInput): void {
  const failures: unknown[] = []
  for (const [unitId, host] of [...owners.get(api) ?? []]) {
    if (api.isDisposed || owners.get(api)?.get(unitId) !== host) continue
    try {
      const result = host.execute(unitId === sourceUnitId ? 'preview' : 'updateLayout', { ...input, unitId,
        ...(unitId === sourceUnitId ? {} : { settings: undefined, layoutConfig: undefined, renderConfig: undefined }) })
      if (result && typeof result === 'object' && 'then' in result) void Promise.resolve(result).catch(error => api.publishObserverEvent('EventListenerError', () => ({ eventName: 'CommandExecuted', error })))
    } catch (error) { failures.push(error) }
  }
  for (const error of failures) api.publishObserverEvent('EventListenerError', () => ({ eventName: 'CommandExecuted', error }))
}
export function requestSheetPrintScreenshot(api: OfficeStudio, unitId: string, options: SheetPrintScreenshotOptions): string | false {
  return !api.isDisposed && (owners.get(api)?.get(unitId)?.getScreenshot?.(options) ?? false)
}
export function requestSheetPrintClipboardScreenshot(api: OfficeStudio, unitId: string): Promise<boolean> {
  return api.isDisposed ? Promise.resolve(false) : owners.get(api)?.get(unitId)?.saveScreenshotToClipboard?.() ?? Promise.resolve(false)
}
export function clearSheetPrintEditors(api: OfficeStudio, unitId?: string): void {
  const units = owners.get(api)
  if (unitId === undefined) {
    owners.delete(api); runtime.delete(api); runtimeGeneration.delete(api)
    const failures: unknown[] = []
    for (const host of units?.values() ?? []) try { host.dispose?.() } catch (error) { failures.push(error) }
    units?.clear()
    if (failures.length) throw new AggregateError(failures, '部分打印宿主释放失败。')
  } else {
    const host = units?.get(unitId); units?.delete(unitId)
    if (!units?.size) owners.delete(api)
    host?.dispose?.()
  }
}
