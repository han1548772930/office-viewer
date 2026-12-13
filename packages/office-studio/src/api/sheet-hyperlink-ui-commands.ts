import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { parseSheetA1Range } from '../features/sheet-workbench/sheet-a1-reference.ts'
import { SHEET_HYPERLINK_OPERATIONS, type SheetHyperlinkRequest } from '../features/sheet-workbench/sheet-hyperlink.ts'

export type SheetHyperlinkUiCommand = typeof SHEET_HYPERLINK_OPERATIONS[keyof typeof SHEET_HYPERLINK_OPERATIONS]
/** Only addresses cross the command boundary. The host reads the actual URL from its current sheet. */
export interface SheetHyperlinkUiInput extends Partial<SheetHyperlinkRequest> {
  hostId?: string
  offset?: number
  pictureId?: string
  preview?: boolean
}
export interface SheetHyperlinkUiHost {
  id: string
  active(): boolean
  focused(): boolean
  selectionKey(): string
  run(command: SheetHyperlinkUiCommand, request: SheetHyperlinkRequest & SheetHyperlinkUiInput): boolean | Promise<boolean>
}
type Owner = SheetHyperlinkUiHost & { unitId: string }
interface Bindings { owners: Set<Owner>; registrations: Disposable[] }
const bindings = new WeakMap<OfficeStudio, Bindings>()

function readInput(raw: unknown): SheetHyperlinkUiInput {
  if (raw === undefined) return {}
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length || Object.values(Object.getOwnPropertyDescriptors(raw)).some(d => !('value' in d))) {
    throw new TypeError('超链接操作需要普通参数对象。')
  }
  const input = raw as SheetHyperlinkUiInput
  for (const field of ['unitId', 'sheetId', 'hostId', 'expectedUserId', 'key', 'pictureId'] as const) {
    const value = input[field]
    if (value !== undefined && (typeof value !== 'string' || !value.trim())) throw new TypeError(`超链接 ${field} 无效。`)
  }
  for (const field of ['expectedRevision', 'expectedHistoryGeneration', 'offset'] as const) {
    const value = input[field]
    if (value !== undefined && (!Number.isSafeInteger(value) || value < 0)) throw new RangeError(`超链接 ${field} 无效。`)
  }
  if (input.pictureId !== undefined && input.offset !== undefined) throw new TypeError('图片链接不接受文字偏移。')
  if (input.preview !== undefined && typeof input.preview !== 'boolean') throw new TypeError('超链接预览参数无效。')
  return input
}
function resolveOwner(api: OfficeStudio, unitId: string, hostId?: string): Owner | undefined {
  const owners = [...(bindings.get(api)?.owners ?? [])].filter(owner => owner.unitId === unitId
    && (hostId === undefined || owner.id === hostId) && owner.active())
  if (owners.length === 1) return owners[0]
  const focused = owners.filter(owner => owner.focused())
  return focused.length === 1 ? focused[0] : undefined
}
function capture(api: OfficeStudio, command: SheetHyperlinkUiCommand, raw: unknown) {
  const input = readInput(raw), unitId = input.unitId ?? api.activeWorkbookId
  if (api.isDisposed || !unitId || api.activeWorkbookId !== unitId || api.editor.state.activeKind !== 'workbook') return
  const model = api.getWorkbookModel(unitId), owner = resolveOwner(api, unitId, input.hostId)
  if (!model || !owner) return
  const sheetId = model.activeSheetId, user = api.currentUserId, revision = api.getWorkbookRevision(unitId)
  const generation = api.editor.history.captureSavepoint(unitId).generation, navigation = api.workbenchNavigationGeneration
  const key = input.key ?? owner.selectionKey(), signature = workbookCommandParamsSignature(raw)
  if (!sheetId || !/^[A-Z]+[1-9][0-9]*$/.test(key) || input.sheetId !== undefined && input.sheetId !== sheetId
    || input.expectedUserId !== undefined && input.expectedUserId !== user
    || input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== generation
    || api.getCommandDisabledReasons(command, unitId).length) return
  const sheet = model.sheets.find(item => item.id === sheetId)
  if (!sheet) return
  const { startRow: row, startColumn: col } = parseSheetA1Range(key, sheet)
  const readable = () => api.assertCanViewRange(unitId, sheetId, { startRow: row, endRow: row, startCol: col, endCol: col })
  readable()
  const request = Object.freeze({ unitId, sheetId, key, hostId: owner.id, expectedUserId: user, expectedRevision: revision,
    expectedHistoryGeneration: generation, offset: input.offset, preview: input.preview, ...(input.pictureId && { pictureId: input.pictureId }) })
  return { unitId, owner, request, assertCurrent() {
    if (api.isDisposed || api.activeWorkbookId !== unitId || api.editor.state.activeKind !== 'workbook'
      || api.getWorkbookModel(unitId) !== model || model.activeSheetId !== sheetId || api.currentUserId !== user
      || api.getWorkbookRevision(unitId) !== revision || api.editor.history.captureSavepoint(unitId).generation !== generation
      || api.workbenchNavigationGeneration !== navigation || resolveOwner(api, unitId, input.hostId) !== owner
      || input.key === undefined && owner.selectionKey() !== key || workbookCommandParamsSignature(raw) !== signature
      || api.getCommandDisabledReasons(command, unitId).length) throw new Error('超链接操作的内容、权限或工作台已更改。')
    readable()
  } }
}
/** The shared BeforeCommandExecute boundary can use this for third-party direct dispatch. */
export function captureSheetHyperlinkUiCommandTarget(api: OfficeStudio, id: string, raw: unknown):
  { unitId: string; assertCurrent(): void } | undefined {
  const command = Object.values(SHEET_HYPERLINK_OPERATIONS).find(value => value === id)
  if (!command) return
  const target = capture(api, command, raw)
  return target && { unitId: target.unitId, assertCurrent: target.assertCurrent }
}

/** One set of transient commands per studio, even with multiple workbench views. */
export function bindSheetHyperlinkUiHost(api: OfficeStudio, unitId: string, host: SheetHyperlinkUiHost): Disposable {
  if (api.isDisposed || !unitId.trim() || !host.id.trim()) throw new Error('超链接界面宿主无效。')
  const state: Bindings = bindings.get(api) ?? { owners: new Set<Owner>(), registrations: [] }
  if ([...state.owners].some(o => o.unitId === unitId && o.id === host.id)) throw new Error('超链接界面宿主 ID 已注册。')
  if (!state.owners.size) {
    try {
      for (const command of Object.values(SHEET_HYPERLINK_OPERATIONS)) {
        const asynchronous = command === SHEET_HYPERLINK_OPERATIONS.copy
        state.registrations.push(api.registerCommand<SheetHyperlinkUiInput | undefined, boolean>(command, raw => {
          workbookCommandGuard(raw)?.()
          const target = capture(api, command, raw)
          if (!target || !state.owners.has(target.owner)) return false
          target.assertCurrent()
          return target.owner.run(command, target.request)
        }, { asynchronous }))
      }
    } catch (error) {
      state.registrations.forEach(registration => registration.dispose())
      throw error
    }
    bindings.set(api, state)
  }
  const owner = { ...host, unitId }
  state.owners.add(owner)
  return { dispose() {
    if (!state.owners.delete(owner) || state.owners.size) return
    bindings.delete(api)
    state.registrations.forEach(registration => registration.dispose())
  } }
}
