import { defineStore } from 'pinia'
import type { CellRange } from '../../domain/model.ts'

export interface WorkbookOutputPermissions { print: boolean; export: boolean }
export interface WorkbookOutputTarget { sheetId: string; range?: CellRange }
export const WORKBOOK_OUTPUT_PERMISSION_COMMAND = 'workbook.operation.set-output-permissions'
const defaults: Readonly<WorkbookOutputPermissions> = Object.freeze({ print: true, export: true })

function dataRecord(value: unknown): asserts value is Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length || Object.values(Object.getOwnPropertyDescriptors(value)).some(property => !property.enumerable || !('value' in property))) throw new TypeError('工作簿输出权限参数必须是普通数据。')
}
export function workbookOutputPermissionPatch(value: unknown): Partial<WorkbookOutputPermissions> {
  dataRecord(value)
  if (Object.keys(value).some(key => key !== 'print' && key !== 'export')
    || Object.hasOwn(value, 'print') && typeof value.print !== 'boolean' || Object.hasOwn(value, 'export') && typeof value.export !== 'boolean') throw new TypeError('工作簿打印/导出权限必须是布尔值。')
  return { ...(Object.hasOwn(value, 'print') ? { print: value.print as boolean } : {}), ...(Object.hasOwn(value, 'export') ? { export: value.export as boolean } : {}) }
}
export function workbookOutputPermissionDefaults(value: unknown): Map<string, Partial<WorkbookOutputPermissions>> {
  dataRecord(value)
  if (Object.keys(value).length > 10_000) throw new RangeError('工作簿输出权限配置超过10000个单元。')
  return new Map(Object.entries(value).map(([unitId, permission]) => {
    if (!unitId.trim() || unitId.length > 4096) throw new TypeError('工作簿输出权限单元身份无效。')
    return [unitId, workbookOutputPermissionPatch(permission)]
  }))
}
export function normalizeWorkbookOutputTargets(value: unknown): WorkbookOutputTarget[] {
  if (!Array.isArray(value) || !value.length || value.length > 16_384 || Object.keys(value).length !== value.length
    || Object.getOwnPropertySymbols(value).length || Object.keys(value).some(key => !/^(?:0|[1-9]\d*)$/.test(key) || Number(key) >= value.length)
    || Object.entries(Object.getOwnPropertyDescriptors(value)).some(([key, property]) => key !== 'length' && (!property.enumerable || !('value' in property)))) throw new TypeError('请选择有效的工作簿输出目标。')
  return value.map(item => {
    dataRecord(item)
    if (Object.keys(item).some(key => key !== 'sheetId' && key !== 'range') || typeof item.sheetId !== 'string' || !item.sheetId.trim()) throw new TypeError('工作簿输出工作表身份无效。')
    if (item.range === undefined) return { sheetId: item.sheetId }
    dataRecord(item.range)
    const range = item.range
    if (Object.keys(range).length !== 4 || Object.keys(range).some(key => !['startRow', 'endRow', 'startCol', 'endCol'].includes(key))
      || Object.entries(range).some(([key, value]) => typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value > (key.endsWith('Row') ? 1_048_575 : 16_383))
      || Number(range.startRow) > Number(range.endRow) || Number(range.startCol) > Number(range.endCol)) throw new TypeError('工作簿输出区域无效。')
    return { sheetId: item.sheetId, range: { startRow: Number(range.startRow), endRow: Number(range.endRow), startCol: Number(range.startCol), endCol: Number(range.endCol) } }
  })
}
export function workbookOutputPermissionCommandInput(value: unknown): { unitId: string; permissions: Partial<WorkbookOutputPermissions>; expectedGeneration?: number } {
  dataRecord(value)
  if (Object.keys(value).some(key => !['unitId', 'permissions', 'expectedGeneration'].includes(key))
    || typeof value.unitId !== 'string' || !value.unitId.trim() || value.unitId.length > 4096
    || value.expectedGeneration !== undefined && (typeof value.expectedGeneration !== 'number' || !Number.isSafeInteger(value.expectedGeneration) || value.expectedGeneration < 1)) throw new TypeError('工作簿输出权限目标或版本无效。')
  return { unitId: value.unitId, permissions: workbookOutputPermissionPatch(value.permissions),
    ...(value.expectedGeneration === undefined ? {} : { expectedGeneration: value.expectedGeneration as number }) }
}

/** Current-user capabilities supplied by the host/authorization service. They
 * are independent from content/history, worksheet edit locks and snapshots.
 * This runtime cache does not claim server authorization or durable identity. */
export const useWorkbookOutputPermissions = defineStore('office-workbook-output-permissions', {
  state: () => ({ entries: new Map<string, { value: WorkbookOutputPermissions; generation: number }>(), counter: 0 }),
  actions: {
    ensure(unitId: string): void { if (!this.entries.has(unitId)) this.entries.set(unitId, { value: { ...defaults }, generation: ++this.counter }) },
    snapshot(unitId: string): WorkbookOutputPermissions { return { ...(this.entries.get(unitId)?.value ?? defaults) } },
    generation(unitId: string): number { return this.entries.get(unitId)?.generation ?? 0 },
    set(unitId: string, input: Partial<WorkbookOutputPermissions>): boolean {
      const patch = workbookOutputPermissionPatch(input); this.ensure(unitId)
      const previous = this.entries.get(unitId)!, next = { ...previous.value, ...patch }
      if (next.print === previous.value.print && next.export === previous.value.export) return false
      this.entries.set(unitId, { value: next, generation: ++this.counter }); return true
    },
    remove(unitId: string): void { this.entries.delete(unitId) },
    clear(): void { this.entries.clear() },
  },
})
