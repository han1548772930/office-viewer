import type { SheetPrintSettings } from '../../domain/sheet-print.ts'
import { normalizeSheetPrintLayout, normalizeSheetPrintRender, normalizeSheetPrintSettings, createSheetPrintSettings, SheetPrintError } from './sheet-print-model.ts'

export const SHEET_PRINT_COMMANDS = Object.freeze({ open: 'sheet.operation.print-open', cancel: 'sheet.operation.cancel-print', confirm: 'sheet.operation.confirm-print',
  print: 'sheet.operation.print', openGrid: 'sheet.operation.open-print-grid-sidebar', closeGrid: 'sheet.operation.close-print-grid-sidebar',
  updateLayout: 'sheet.operation.update-print-layout-config', updateRender: 'sheet.operation.update-print-render-config', preview: 'sheet.operation.update-print-preview-settings', screenshot: 'sheet.operation.screenshot', set: 'sheet.command.set-print-settings' })
export const SHEET_PRINT_COMMAND_IDS: readonly string[] = Object.freeze(Object.values(SHEET_PRINT_COMMANDS))
export type SheetPrintAction = Exclude<keyof typeof SHEET_PRINT_COMMANDS, 'set'>
export interface SheetPrintCommandInput {
  unitId: string; sheetId?: string; settings?: SheetPrintSettings | null; layoutConfig?: Record<string, unknown>; renderConfig?: Record<string, unknown>
  expectedRevision?: number; expectedHistoryGeneration?: number; expectedUserId?: string; host?: { unitId: string; sheetId: string }
}
export function sheetPrintCommandInput(value: unknown): SheetPrintCommandInput {
  const invalid = (): never => { throw new SheetPrintError('SHEET_PRINT_INVALID', '打印命令参数无效。') }
  const plain = (raw: unknown): raw is Record<string, unknown> => raw !== null && typeof raw === 'object' && !Array.isArray(raw)
    && [Object.prototype, null].includes(Object.getPrototypeOf(raw)) && !Object.getOwnPropertySymbols(raw).length
    && Object.values(Object.getOwnPropertyDescriptors(raw)).every(field => field.enumerable && 'value' in field)
  if (!plain(value)) return invalid()
  if (Object.keys(value).some(key => !['unitId', 'sheetId', 'settings', 'layoutConfig', 'renderConfig', 'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host'].includes(key))) invalid()
  if (typeof value.unitId !== 'string' || !value.unitId.trim() || value.unitId.length > 1024) return invalid()
  for (const key of ['sheetId', 'expectedUserId'] as const) if (value[key] !== undefined && (typeof value[key] !== 'string' || !value[key].trim())) invalid()
  for (const key of ['expectedRevision', 'expectedHistoryGeneration'] as const) if (value[key] !== undefined
    && (typeof value[key] !== 'number' || !Number.isSafeInteger(value[key]) || value[key] < (key === 'expectedRevision' ? 0 : 1))) invalid()
  if (value.host !== undefined && (!plain(value.host) || Object.keys(value.host).some(key => !['unitId', 'sheetId'].includes(key))
    || typeof value.host.unitId !== 'string' || !value.host.unitId || typeof value.host.sheetId !== 'string' || !value.host.sheetId)) invalid()
  if (value.settings !== undefined && (value.layoutConfig !== undefined || value.renderConfig !== undefined)) invalid()
  const result: SheetPrintCommandInput = { unitId: value.unitId }
  if (value.sheetId !== undefined) result.sheetId = value.sheetId as string
  if (value.expectedRevision !== undefined) result.expectedRevision = value.expectedRevision as number
  if (value.expectedHistoryGeneration !== undefined) result.expectedHistoryGeneration = value.expectedHistoryGeneration as number
  if (value.expectedUserId !== undefined) result.expectedUserId = value.expectedUserId as string
  if (value.host !== undefined) result.host = { ...(value.host as { unitId: string; sheetId: string }) }
  if (value.settings !== undefined) result.settings = value.settings === null ? null : normalizeSheetPrintSettings(value.settings)
  if (value.layoutConfig !== undefined) { normalizeSheetPrintLayout(value.layoutConfig, false); result.layoutConfig = { ...(value.layoutConfig as Record<string, unknown>) } }
  if (value.renderConfig !== undefined) { normalizeSheetPrintRender(value.renderConfig); result.renderConfig = { ...(value.renderConfig as Record<string, unknown>) } }
  return result
}
export function sheetPrintSettingsForCommand(source: SheetPrintSettings | undefined, input: SheetPrintCommandInput): SheetPrintSettings | undefined {
  if (input.settings !== undefined) return input.settings === null ? undefined : normalizeSheetPrintSettings(input.settings)
  const current = source ? normalizeSheetPrintSettings(source) : createSheetPrintSettings()
  for (const local of Object.values(current.sheets ?? {})) {
    if (local.layout && input.layoutConfig) for (const key of Object.keys(input.layoutConfig)) delete local.layout[key as keyof NonNullable<typeof local.layout>]
    if (local.render && input.renderConfig) for (const key of Object.keys(input.renderConfig)) delete local.render[key as keyof NonNullable<typeof local.render>]
  }
  return normalizeSheetPrintSettings({ ...current, layout: { ...current.layout, ...input.layoutConfig }, render: { ...current.render, ...input.renderConfig } })
}
