import { clonePivotCommandInput } from './pivot-command-runtime.ts'

/** Native Facade calls can address inactive units; captured workbench input requires its active host. */
export interface SlicerCommandContext {
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedNavigationGeneration?: number
  expectedUserId?: string
  host?: 'workbench'
  signal?: AbortSignal
  timeoutMs?: number
}

/** Runtime cancellation remains outside the detached command DTO and saved content. */
export function slicerCommandContext(value: SlicerCommandContext): SlicerCommandContext {
  const context = clonePivotCommandInput(value)
  const fields = new Set(['expectedRevision', 'expectedHistoryGeneration', 'expectedNavigationGeneration',
    'expectedUserId', 'host', 'signal', 'timeoutMs'])
  if (Object.keys(context).some(key => !fields.has(key))) throw new TypeError('切片器命令上下文包含未知字段。')
  for (const [key, minimum] of [['expectedRevision', 0], ['expectedHistoryGeneration', 1], ['expectedNavigationGeneration', 0]] as const) {
    const number = context[key]
    if (number !== undefined && (!Number.isSafeInteger(number) || number < minimum)) throw new TypeError('切片器命令版本无效。')
  }
  if (context.host !== undefined && context.host !== 'workbench'
    || context.expectedUserId !== undefined && (typeof context.expectedUserId !== 'string' || !context.expectedUserId.trim())) {
    throw new TypeError('切片器命令宿主或用户无效。')
  }
  return context
}
