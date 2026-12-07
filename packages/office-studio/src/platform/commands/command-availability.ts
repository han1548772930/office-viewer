import type { Disposable } from '../../api/events.ts'

export interface OfficeCommandDisableReason { readonly id: string; readonly message: string }
export interface OfficeCommandLockOptions { unitId?: string }
export class OfficeCommandDisabledError extends Error {
  readonly code = 'COMMAND_DISABLED'
  readonly commandId: string
  readonly reasons: readonly OfficeCommandDisableReason[]
  constructor(commandId: string, reasons: readonly OfficeCommandDisableReason[]) {
    super(reasons.map(reason => reason.message).join('；'));
    this.commandId = commandId
    this.reasons = reasons
     this.name = 'OfficeCommandDisabledError'
  }
}
interface Lease { commands: ReadonlySet<string>; reason: OfficeCommandDisableReason; unitId?: string }

/** ONLYOFFICE common/main/lib/util/utils.js lockControls retains every active
 * cause. Here each registration additionally owns a lease, so releasing one
 * plugin/task cannot release another registration of the same reason. */
export class CommandAvailability {
  private readonly leases = new Map<symbol, Lease>()
  private readonly changed: () => void
  constructor(changed: () => void) {
    this.changed = changed
  }
  acquire(commandIds: readonly string[], reason: OfficeCommandDisableReason, options: OfficeCommandLockOptions = {}): Disposable {
    if (!Array.isArray(commandIds) || !commandIds.length || commandIds.length > 4096
      || commandIds.some(id => typeof id !== 'string' || !id.trim() || id.length > 4096)
      || !reason || typeof reason.id !== 'string' || !reason.id.trim() || reason.id.length > 256
      || typeof reason.message !== 'string' || !reason.message.trim() || reason.message.length > 4096
      || options.unitId !== undefined && (typeof options.unitId !== 'string' || !options.unitId.trim())) throw new TypeError('命令禁用原因或目标无效。')
    const token = Symbol(reason.id)
    this.leases.set(token, { commands: new Set(commandIds), reason: Object.freeze({ id: reason.id, message: reason.message }), unitId: options.unitId })
    this.changed()
    return { dispose: () => { if (this.leases.delete(token)) this.changed() } }
  }
  reasons(commandId: string, unitId?: string): readonly OfficeCommandDisableReason[] {
    const reasons = new Map<string, OfficeCommandDisableReason>()
    for (const lease of this.leases.values()) if (lease.commands.has(commandId) && (lease.unitId === undefined || lease.unitId === unitId)) {
      reasons.set(JSON.stringify([lease.reason.id, lease.reason.message]), lease.reason)
    }
    return Object.freeze([...reasons.values()])
  }
  assertEnabled(commandId: string, unitId?: string): void {
    const reasons = this.reasons(commandId, unitId)
    if (reasons.length) throw new OfficeCommandDisabledError(commandId, reasons)
  }
  clear(unitId?: string): void {
    let changed = false
    for (const [token, lease] of this.leases) if (unitId === undefined || lease.unitId === unitId) { this.leases.delete(token); changed = true }
    if (changed) this.changed()
  }
}
