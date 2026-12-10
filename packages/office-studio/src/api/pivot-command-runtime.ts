import { cloneCommandPayload } from '../platform/commands/command-payload.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard } from './workbook-command-guards.ts'

/** Abort signals are runtime owners, never snapshot or event payload data. */
export function pivotCommandParts(value: unknown): { dto: unknown; signal?: AbortSignal } {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return { dto: value }
  if (![Object.prototype, null].includes(Object.getPrototypeOf(value)) || Object.getOwnPropertySymbols(value).length)
    throw new TypeError('透视命令参数必须是普通数据对象。')
  const descriptors = Object.getOwnPropertyDescriptors(value), dto: Record<string, unknown> = {}
  for (const [key, descriptor] of Object.entries(descriptors)) {
    if (!('value' in descriptor)) throw new TypeError('透视命令参数必须是普通数据字段。')
    if (key !== 'signal' && descriptor.enumerable) dto[key] = descriptor.value
  }
  const signal: unknown = descriptors.signal?.value
  if (signal !== undefined) {
    const getter = Object.getOwnPropertyDescriptor(AbortSignal.prototype, 'aborted')?.get
    try { if (!getter || typeof getter.call(signal) !== 'boolean') throw new TypeError() }
    catch { throw new TypeError('透视命令取消信号无效。') }
  }
  const timeout = dto.timeoutMs
  if (timeout !== undefined && (typeof timeout !== 'number' || !Number.isFinite(timeout) || timeout <= 0 || timeout > 2_147_483_647))
    throw new RangeError('透视命令超时时间无效。')
  return { dto, signal: signal as AbortSignal | undefined }
}

export function clonePivotCommandInput<T extends object>(value: T): T {
  const guard = workbookCommandGuard(value)
  guard?.()
  const { dto, signal } = pivotCommandParts(value)
  if (!dto || typeof dto !== 'object' || Array.isArray(dto)) throw new TypeError('透视命令参数必须是对象。')
  const input = { ...cloneCommandPayload(dto), ...(signal === undefined ? {} : { signal }) } as T
  return guard ? bindWorkbookCommandGuard(input, guard) : input
}
