import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard } from './workbook-command-guards.ts'

/** Existing project ID plus the fixed Univer 1.6.3 operation ID. */
export const SHEET_ACTIVATION_OPERATION = 'sheet.operation.set-active-sheet'
export const SET_WORKSHEET_ACTIVE_OPERATION = 'sheet.operation.set-worksheet-active'
export const SHEET_ACTIVATION_OPERATION_IDS = [SHEET_ACTIVATION_OPERATION, SET_WORKSHEET_ACTIVE_OPERATION] as const
/** Fixed Univer command: yield to the focused tab before its view operation. */
export const SET_WORKSHEET_ACTIVATE_COMMAND = 'sheet.command.set-worksheet-activate'
export const SHEET_ACTIVATION_COMMAND_IDS = [SET_WORKSHEET_ACTIVATE_COMMAND, ...SHEET_ACTIVATION_OPERATION_IDS] as const

export interface SheetActivationCommandInput {
  unitId: string
  subUnitId: string
  sheetId?: string
  /** Project Facade/UI compatibility: also activate the target workbook unit. */
  activateUnit?: boolean
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedNavigationGeneration?: number
  expectedUserId?: string
  host?: 'workbench'
}

/** The public command can resolve omitted identifiers from the current workbook. */
export interface WorksheetActivateCommandInput extends Omit<SheetActivationCommandInput, 'unitId' | 'subUnitId'> {
  unitId?: string
  subUnitId?: string
}

const keys = ['unitId', 'subUnitId', 'sheetId', 'activateUnit', 'expectedRevision', 'expectedHistoryGeneration',
  'expectedNavigationGeneration', 'expectedUserId', 'host'] as const
function fields(raw: unknown): unknown[] | undefined {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return undefined
  const result: unknown[] = []
  for (const key of keys) {
    const descriptor = Object.getOwnPropertyDescriptor(raw, key)
    if (descriptor && !('value' in descriptor)) return undefined
    result.push(descriptor?.value)
  }
  return result
}

function resolveWorksheetActivateInput(studio: OfficeStudio, raw: unknown): SheetActivationCommandInput | undefined {
  const values = fields(raw === undefined ? {} : raw)
  if (!values) return undefined
  const supplied = Object.fromEntries(keys.map((key, index) => [key, values[index]]))
  const unitId = supplied.unitId === undefined ? studio.activeWorkbookId : supplied.unitId
  const model = typeof unitId === 'string' ? studio.getWorkbookModel(unitId) : undefined
  const subUnitId = supplied.subUnitId === undefined && supplied.sheetId === undefined
    ? model?.activeSheetId : supplied.subUnitId
  return parseSheetActivationInput({ ...supplied, unitId, subUnitId })
}

/** Required source identifiers have no implicit active-unit fallback. */
export function parseSheetActivationInput(raw: unknown): SheetActivationCommandInput | undefined {
  const values = fields(raw)
  if (!values) return undefined
  const data = Object.fromEntries(keys.map((key, index) => [key, values[index]]))
  const unitId = data.unitId, subUnitId = data.subUnitId ?? data.sheetId
  if (typeof unitId !== 'string' || !unitId.trim() || typeof subUnitId !== 'string' || !subUnitId.trim()
    || data.subUnitId !== undefined && data.subUnitId !== subUnitId || data.sheetId !== undefined && data.sheetId !== subUnitId) return undefined
  if (data.activateUnit !== undefined && typeof data.activateUnit !== 'boolean'
    || data.host !== undefined && data.host !== 'workbench'
    || data.expectedUserId !== undefined && (typeof data.expectedUserId !== 'string' || !data.expectedUserId.trim())) return undefined
  for (const key of ['expectedRevision', 'expectedHistoryGeneration', 'expectedNavigationGeneration'] as const) {
    const value = data[key]
    if (value !== undefined && (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0)) return undefined
  }
  return { unitId, subUnitId, ...(data.sheetId === undefined ? {} : { sheetId: data.sheetId as string }),
    ...(data.activateUnit === undefined ? {} : { activateUnit: data.activateUnit as boolean }),
    ...(data.host === undefined ? {} : { host: 'workbench' as const }),
    ...(data.expectedUserId === undefined ? {} : { expectedUserId: data.expectedUserId as string }),
    ...Object.fromEntries(['expectedRevision', 'expectedHistoryGeneration', 'expectedNavigationGeneration']
      .flatMap(key => data[key] === undefined ? [] : [[key, data[key]]])) }
}

/** Called before generic command callbacks and again on the view candidate. */
export function captureSheetActivationTarget(studio: OfficeStudio, commandId: string, raw: unknown) {
  if (!(SHEET_ACTIVATION_COMMAND_IDS as readonly string[]).includes(commandId)) return undefined
  const input = commandId === SET_WORKSHEET_ACTIVATE_COMMAND ? resolveWorksheetActivateInput(studio, raw) : parseSheetActivationInput(raw)
  const before = fields(raw)
  const guard = workbookCommandGuard(raw)
  const unitId = input?.unitId, model = unitId ? studio.getWorkbookModel(unitId) : undefined
  const target = model?.sheets.find(sheet => sheet.id === input?.subUnitId)
  const userId = studio.currentUserId, revision = model && unitId ? studio.getWorkbookRevision(unitId) : undefined
  // A background workbook may create its history lazily on its first savepoint.
  const historyGeneration = model && unitId ? studio.editor.history.captureSavepoint(unitId).generation : undefined
  const history = unitId ? studio.editor.history.units[unitId] : undefined
  const navigationGeneration = studio.workbenchNavigationGeneration
  const identity = () => {
    const next = fields(raw)
    if (studio.isDisposed || studio.currentUserId !== userId || studio.workbenchNavigationGeneration !== navigationGeneration
      || workbookCommandGuard(raw) !== guard
      || !!before !== !!next || before && next && (before.length !== next.length || before.some((value, index) => !Object.is(value, next[index])))
      || unitId && (studio.getWorkbookModel(unitId) !== model || model?.sheets.find(sheet => sheet.id === input?.subUnitId) !== target
        || studio.editor.history.units[unitId] !== history || model && (studio.getWorkbookRevision(unitId) !== revision
          || studio.editor.history.captureSavepoint(unitId).generation !== historyGeneration))
      || input?.expectedRevision !== undefined && input.expectedRevision !== revision
      || input?.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
      || input?.expectedNavigationGeneration !== undefined && input.expectedNavigationGeneration !== navigationGeneration
      || input?.expectedUserId !== undefined && input.expectedUserId !== userId
      || input?.host === 'workbench' && (studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook')) {
      throw new DOMException('工作表激活的文档、用户、历史、宿主或参数已更改。', 'AbortError')
    }
  }
  return { unitId, input, assertCurrent() {
    identity()
    if (guard) { guard(); identity() }
    if (!input || !model || !target) return
    studio.assertCanViewWorksheet(input.unitId, input.subUnitId)
    if (SHEET_ACTIVATION_COMMAND_IDS.some(id => studio.getCommandDisabledReasons(id, input.unitId).length)) {
      throw new Error('工作表激活命令已被禁用。')
    }
    identity()
  } }
}

export function registerSheetActivationCommands(studio: OfficeStudio): Disposable {
  const registrations = SHEET_ACTIVATION_OPERATION_IDS.map(id => studio.registerCommand<SheetActivationCommandInput | undefined, boolean>(id, raw => {
    const captured = captureSheetActivationTarget(studio, id, raw), input = captured?.input
    if (!captured || !input || !studio.getWorkbookModel(input.unitId)?.sheets.some(sheet => sheet.id === input.subUnitId)) return false
    captured.assertCurrent()
    return studio.applySheetActivationOperation(input.unitId, input.subUnitId, captured.assertCurrent, input.activateUnit === true)
  }))
  registrations.push(studio.registerCommand<WorksheetActivateCommandInput | undefined, boolean>(SET_WORKSHEET_ACTIVATE_COMMAND, async raw => {
    const captured = captureSheetActivationTarget(studio, SET_WORKSHEET_ACTIVATE_COMMAND, raw), input = captured?.input
    if (!captured || !input || !studio.getWorkbookModel(input.unitId)?.sheets.some(sheet => sheet.id === input.subUnitId)) return false
    captured.assertCurrent()
    // Univer 1.6.3 set-worksheet-activate.command.ts yields four milliseconds.
    // Keep the captured source across that task boundary rather than resolving
    // a replacement active workbook or tab when the timer completes.
    await new Promise<void>(resolve => setTimeout(resolve, 4))
    captured.assertCurrent()
    const guard = workbookCommandGuard(raw), request = { ...input }
    return studio.executeCommandSync<SheetActivationCommandInput, boolean>(SET_WORKSHEET_ACTIVE_OPERATION,
      guard ? bindWorkbookCommandGuard(request, guard) : request)
  }, { asynchronous: true }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
