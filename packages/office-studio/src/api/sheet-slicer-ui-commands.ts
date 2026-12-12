import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { SLICER_PUBLIC_COMMANDS } from '../features/slicer/slicer-public-info.ts'

export const SHEET_SLICER_INSERT_DIALOG = 'sheet.operation.open-slicer-insert-dialog' as const
export interface SheetSlicerUiInput {
  control: 'slicer' | 'timeline'
  unitId?: string
  sheetId?: string
  hostId?: string
  expectedUserId?: string
  expectedRevision?: number
  expectedHistoryGeneration?: number
}
export interface SheetSlicerUiHost {
  id: string
  active(): boolean
  focused(): boolean
  selectionKey(): string
  canOpen(control: SheetSlicerUiInput['control']): boolean
  open(control: SheetSlicerUiInput['control']): boolean
}
type Owner = SheetSlicerUiHost & { unitId: string }
const bindings = new WeakMap<OfficeStudio, { owners: Set<Owner>; registration: Disposable }>()
const ids = ['unitId', 'sheetId', 'hostId', 'expectedUserId'] as const
const versions = ['expectedRevision', 'expectedHistoryGeneration'] as const
const fields = new Set<string>(['control', ...ids, ...versions])

/** The current selection is the only source for this operation. Never silently redirect an explicit target. */
export function sheetSlicerUiInput(raw: unknown): SheetSlicerUiInput {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length || Object.entries(Object.getOwnPropertyDescriptors(raw))
      .some(([name, field]) => !fields.has(name) || !field.enumerable || !('value' in field))) {
    throw new TypeError('切片器插入窗口仅接受当前选区的普通参数。')
  }
  const input = raw as SheetSlicerUiInput
  if (input.control !== 'slicer' && input.control !== 'timeline') throw new TypeError('请选择切片器或时间线。')
  for (const key of ids) {
    const value = input[key]
    if (value !== undefined && (typeof value !== 'string' || !value.trim())) throw new TypeError(`切片器 ${key} 无效。`)
  }
  for (const key of versions) {
    const value = input[key]
    if (value !== undefined && (!Number.isSafeInteger(value) || value < 0)) throw new RangeError(`切片器 ${key} 无效。`)
  }
  return input
}

function findHost(api: OfficeStudio, unitId: string, input: SheetSlicerUiInput): Owner | undefined {
  const candidates = [...bindings.get(api)?.owners ?? []].filter(o => o.unitId === unitId && o.active())
  if (input.hostId !== undefined) return candidates.find(o => o.id === input.hostId)
  if (candidates.length === 1) return candidates[0]
  const focused = candidates.filter(o => o.focused())
  return focused.length === 1 ? focused[0] : undefined
}

/** Capture even a missing or ambiguous owner, so BeforeCommandExecute cannot supply a different one. */
export function captureSheetSlicerUiCommandTarget(api: OfficeStudio, raw: unknown) {
  const input = sheetSlicerUiInput(raw), unitId = input.unitId ?? api.activeWorkbookId, control = input.control
  const signature = workbookCommandParamsSignature(input), navigation = api.workbenchNavigationGeneration
  const model = unitId ? api.getWorkbookModel(unitId) : undefined, sheetId = model?.activeSheetId
  const owner = unitId ? findHost(api, unitId, input) : undefined, key = owner?.selectionKey()
  const revision = unitId ? api.getWorkbookRevision(unitId) : undefined, user = api.currentUserId
  const generation = unitId && model ? api.editor.history.captureSavepoint(unitId).generation : undefined
  const available = () => !!unitId && !!model && !!sheetId && !!owner && api.activeWorkbookId === unitId
    && api.editor.state.activeKind === 'workbook' && (input.sheetId === undefined || input.sheetId === sheetId)
    && (input.expectedUserId === undefined || input.expectedUserId === user)
    && (input.expectedRevision === undefined || input.expectedRevision === revision)
    && (input.expectedHistoryGeneration === undefined || input.expectedHistoryGeneration === generation)
    && [SHEET_SLICER_INSERT_DIALOG, `sheet.operation.open-${control}`,
      control === 'slicer' ? SLICER_PUBLIC_COMMANDS.insert : SLICER_PUBLIC_COMMANDS.insertTimeline]
      .every(id => !api.getCommandDisabledReasons(id, unitId).length) && owner.canOpen(control)
  const ready = available()
  return { unitId: unitId ?? undefined, ready, owner, control, assertCurrent() {
    workbookCommandGuard(raw)?.()
    if (api.isDisposed || workbookCommandParamsSignature(sheetSlicerUiInput(raw)) !== signature
      || api.workbenchNavigationGeneration !== navigation || api.currentUserId !== user
      || (input.unitId ?? api.activeWorkbookId) !== unitId || unitId && (api.getWorkbookModel(unitId) !== model
        || model?.activeSheetId !== sheetId || api.getWorkbookRevision(unitId) !== revision
        || model && api.editor.history.captureSavepoint(unitId).generation !== generation
        || findHost(api, unitId, input) !== owner) || owner?.selectionKey() !== key || available() !== ready) {
      throw new Error('切片器插入窗口的选区、工作台、权限或参数已更改。')
    }
  } }
}

export function bindSheetSlicerUiHost(api: OfficeStudio, unitId: string, host: SheetSlicerUiHost): Disposable {
  if (api.isDisposed || !unitId.trim() || !host.id.trim()) throw new Error('切片器界面宿主无效。')
  let state = bindings.get(api)
  if (!state) {
    const owners = new Set<Owner>()
    const registration = api.registerCommand<SheetSlicerUiInput, boolean>(SHEET_SLICER_INSERT_DIALOG, raw => {
      const target = captureSheetSlicerUiCommandTarget(api, raw)
      if (!target.ready || !target.owner || !owners.has(target.owner)) return false
      target.assertCurrent()
      return target.owner.open(target.control)
    }, { asynchronous: false })
    state = { owners, registration }
    bindings.set(api, state)
  }
  const { owners, registration } = state
  if ([...owners].some(o => o.unitId === unitId && o.id === host.id)) throw new Error('切片器界面宿主 ID 已注册。')
  const owner = { ...host, unitId }
  owners.add(owner)
  return { dispose() {
    if (!owners.delete(owner) || owners.size) return
    bindings.delete(api)
    registration.dispose()
  } }
}
