import { defineStore } from 'pinia'

export interface WorkbookProtectionPermissions { createProtect: boolean; manageProtect: boolean }
export const WORKBOOK_PROTECTION_PERMISSION_COMMAND = 'workbook.operation.set-protection-permissions'
const defaults: Readonly<WorkbookProtectionPermissions> = Object.freeze({ createProtect: true, manageProtect: true })

function dataRecord(value: unknown): asserts value is Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length || Object.values(Object.getOwnPropertyDescriptors(value)).some(field => !field.enumerable || !('value' in field)))
    throw new TypeError('工作簿保护权限参数必须是普通数据。')
}
export function workbookProtectionPermissionPatch(value: unknown): Partial<WorkbookProtectionPermissions> {
  dataRecord(value)
  if (Object.keys(value).some(key => !['createProtect', 'manageProtect'].includes(key))
    || Object.values(value).some(field => typeof field !== 'boolean')) throw new TypeError('工作簿保护权限必须是布尔值。')
  return { ...(Object.hasOwn(value, 'createProtect') ? { createProtect: value.createProtect as boolean } : {}),
    ...(Object.hasOwn(value, 'manageProtect') ? { manageProtect: value.manageProtect as boolean } : {}) }
}
export function workbookProtectionPermissionDefaults(value: unknown): Map<string, Partial<WorkbookProtectionPermissions>> {
  dataRecord(value)
  if (Object.keys(value).length > 10_000) throw new RangeError('工作簿保护权限配置超过预算。')
  return new Map(Object.entries(value).map(([id, permissions]) => {
    if (!id.trim() || id.length > 4096 || id.includes('\0')) throw new TypeError('工作簿保护权限身份无效。')
    return [id, workbookProtectionPermissionPatch(permissions)]
  }))
}
export function workbookProtectionPermissionCommandInput(value: unknown): { unitId: string; permissions: Partial<WorkbookProtectionPermissions>; expectedGeneration?: number } {
  dataRecord(value)
  if (Object.keys(value).some(key => !['unitId', 'permissions', 'expectedGeneration'].includes(key))
    || typeof value.unitId !== 'string' || !value.unitId.trim() || value.unitId.length > 4096
    || value.expectedGeneration !== undefined && (typeof value.expectedGeneration !== 'number' || !Number.isSafeInteger(value.expectedGeneration) || value.expectedGeneration < 1))
    throw new TypeError('工作簿保护权限目标或版本无效。')
  return { unitId: value.unitId, permissions: workbookProtectionPermissionPatch(value.permissions),
    ...(value.expectedGeneration === undefined ? {} : { expectedGeneration: value.expectedGeneration as number }) }
}

/** Host capabilities are separate from author rules, snapshots and undo. The
 * collaboration guard remains responsible for the server's authorization. */
export const useWorkbookProtectionPermissions = defineStore('office-workbook-protection-permissions', {
  state: () => ({ entries: new Map<string, { value: WorkbookProtectionPermissions; generation: number }>(), counter: 0 }),
  actions: {
    ensure(id: string): void { if (!this.entries.has(id)) this.entries.set(id, { value: { ...defaults }, generation: ++this.counter }) },
    snapshot(id: string): WorkbookProtectionPermissions { return { ...(this.entries.get(id)?.value ?? defaults) } },
    generation(id: string): number { return this.entries.get(id)?.generation ?? 0 },
    set(id: string, value: Partial<WorkbookProtectionPermissions>): boolean {
      const patch = workbookProtectionPermissionPatch(value); this.ensure(id)
      const previous = this.entries.get(id)!, next = { ...previous.value, ...patch }
      if (next.createProtect === previous.value.createProtect && next.manageProtect === previous.value.manageProtect) return false
      this.entries.set(id, { value: next, generation: ++this.counter }); return true
    },
    remove(id: string): void { this.entries.delete(id) },
    clear(): void { this.entries.clear() },
  },
})
