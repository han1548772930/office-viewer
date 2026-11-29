import type { SheetWatermarkModel } from '../../domain/sheet-watermark.ts'
import { normalizeSheetWatermark } from './sheet-watermark-model.ts'

export const SHEET_WATERMARK_COMMANDS = { set: 'sheet.command.set-watermark', remove: 'sheet.command.delete-watermark', open: 'sheet.operation.open-watermark' } as const
export const SHEET_WATERMARK_COMMAND_IDS: readonly string[] = Object.freeze(Object.values(SHEET_WATERMARK_COMMANDS))
export interface SheetWatermarkTarget {
  unitId: string; sheetId?: string; subUnitId?: string
  expectedRevision?: number; expectedHistoryGeneration?: number; expectedUserId?: string
  host?: { unitId: string; sheetId: string }
}
export interface SheetWatermarkSetInput extends SheetWatermarkTarget { watermark: SheetWatermarkModel }
export function sheetWatermarkCommandInput(value: unknown, set = false): SheetWatermarkTarget | SheetWatermarkSetInput {
  if (!value || typeof value !== 'object' || Array.isArray(value)
    || ![Object.prototype, null].includes(Object.getPrototypeOf(value)) || Object.getOwnPropertySymbols(value).length
    || Object.values(Object.getOwnPropertyDescriptors(value)).some(property => !property.enumerable || !('value' in property))) throw new TypeError('水印命令参数无效。')
  const raw = value as Record<string, unknown>, keys = ['unitId', 'sheetId', 'subUnitId', 'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host', ...(set ? ['watermark'] : [])]
  if (Object.keys(raw).some(key => !keys.includes(key)) || typeof raw.unitId !== 'string' || !raw.unitId.trim()) throw new TypeError('水印命令目标无效。')
  for (const key of ['sheetId', 'subUnitId', 'expectedUserId'] as const) if (raw[key] !== undefined && (typeof raw[key] !== 'string' || !raw[key].trim())) throw new TypeError('水印宿主身份无效。')
  if (raw.sheetId !== undefined && raw.subUnitId !== undefined && raw.sheetId !== raw.subUnitId) throw new TypeError('水印工作表身份冲突。')
  for (const key of ['expectedRevision', 'expectedHistoryGeneration'] as const) if (raw[key] !== undefined
    && (typeof raw[key] !== 'number' || !Number.isSafeInteger(raw[key]) || raw[key] < (key === 'expectedRevision' ? 0 : 1))) throw new TypeError('水印内容或历史版本无效。')
  if (raw.host !== undefined && (!raw.host || typeof raw.host !== 'object' || Array.isArray(raw.host)
    || ![Object.prototype, null].includes(Object.getPrototypeOf(raw.host)) || Object.getOwnPropertySymbols(raw.host).length
    || Object.values(Object.getOwnPropertyDescriptors(raw.host)).some(property => !property.enumerable || !('value' in property))
    || Object.keys(raw.host).some(key => !['unitId', 'sheetId'].includes(key)) || typeof (raw.host as Record<string, unknown>).unitId !== 'string'
    || !(raw.host as Record<string, unknown>).unitId || typeof (raw.host as Record<string, unknown>).sheetId !== 'string'
    || !(raw.host as Record<string, unknown>).sheetId)) throw new TypeError('水印编辑器宿主无效。')
  const target: SheetWatermarkTarget = { unitId: raw.unitId,
    ...(raw.sheetId === undefined ? {} : { sheetId: raw.sheetId as string }), ...(raw.subUnitId === undefined ? {} : { subUnitId: raw.subUnitId as string }),
    ...(raw.expectedRevision === undefined ? {} : { expectedRevision: raw.expectedRevision as number }),
    ...(raw.expectedHistoryGeneration === undefined ? {} : { expectedHistoryGeneration: raw.expectedHistoryGeneration as number }),
    ...(raw.expectedUserId === undefined ? {} : { expectedUserId: raw.expectedUserId as string }),
    ...(raw.host === undefined ? {} : { host: { ...(raw.host as SheetWatermarkTarget['host'])! } }) }
  return set ? { ...target, watermark: normalizeSheetWatermark(raw.watermark) } : target
}
