import type { ApiRange, Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { parseSparklineReference, sparklineCellAddress } from '../features/sparkline/sparkline-reference.ts'

export const SHEET_SPARKLINE_OPEN_PANEL = 'sheet.operation.open-sparkline-panel' as const
export const SHEET_SPARKLINE_OPEN_SELECTOR = 'sheet.operation.open-sparkline-selector' as const
export type SheetSparklineUiCommand = typeof SHEET_SPARKLINE_OPEN_PANEL | typeof SHEET_SPARKLINE_OPEN_SELECTOR
export interface SheetSparklinePrimary extends Partial<ApiRange> {
  actualRow: number
  actualColumn: number
  isMerged?: boolean
  isMergedMainCell?: boolean
}
export interface SheetSparklineUiInput {
  unitId?: string
  subUnitId?: string
  sheetId?: string
  hostId?: string
  range?: ApiRange
  ranges?: readonly ApiRange[]
  primary?: string | SheetSparklinePrimary
  groupId?: string
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedUserId?: string
}
export interface SheetSparklineUiHost {
  id: string
  active(): boolean
  focused(): boolean
  selectionKey(): string
  canOpen(): boolean
  open(command: SheetSparklineUiCommand, input: Readonly<SheetSparklineUiInput>): boolean
}

type Owner = SheetSparklineUiHost & { unitId: string }
const bindings = new WeakMap<OfficeStudio, { owners: Set<Owner>; registrations: Disposable[] }>()
const fields = ['unitId', 'sheetId', 'subUnitId', 'hostId', 'range', 'ranges', 'primary', 'groupId', 'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId']
const coordinates = ['startRow', 'startColumn', 'endRow', 'endColumn'] as const
const rangeFields = [...coordinates, 'sheetId', 'unitId', 'rangeType']
function plain(value: unknown, keys: readonly string[]): void {
  if (!value || typeof value !== 'object' || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length || Object.entries(Object.getOwnPropertyDescriptors(value))
      .some(([key, descriptor]) => !keys.includes(key) || !descriptor.enumerable || !('value' in descriptor))) {
    throw new TypeError('迷你图面板需要普通数据参数。')
  }
}
function validateRange(range: ApiRange): void {
  if (!coordinates.every(key => Number.isSafeInteger(range[key])) || range.startRow < 0 || range.startColumn < 0
    || range.startRow > range.endRow || range.startColumn > range.endColumn || range.endRow > 1048575 || range.endColumn > 16383
    || range.rangeType !== undefined && ![0, 1, 2, 3].includes(range.rangeType)) throw new RangeError('迷你图范围无效。')
}
export function sparklinePrimaryAddress(primary: NonNullable<SheetSparklineUiInput['primary']>): string {
  if (typeof primary === 'string') {
    const ref = parseSparklineReference(primary)
    if (!ref || ref.sheetName !== undefined || ref.first.row !== ref.last.row || ref.first.column !== ref.last.column) {
      throw new RangeError('请指定单个迷你图主单元格。')
    }
    return sparklineCellAddress(ref.first.row, ref.first.column)
  }
  plain(primary, [...rangeFields, 'actualRow', 'actualColumn', 'isMerged', 'isMergedMainCell'])
  const { actualRow, actualColumn } = primary
  if (coordinates.some(key => primary[key] !== undefined)) {
    validateRange(primary as ApiRange)
    if (actualRow < primary.startRow! || actualRow > primary.endRow! || actualColumn < primary.startColumn! || actualColumn > primary.endColumn!) {
      throw new RangeError('迷你图主单元格坐标与范围不一致。')
    }
  }
  for (const value of [primary.isMerged, primary.isMergedMainCell]) {
    if (value !== undefined && typeof value !== 'boolean') throw new TypeError('主单元格合并标记无效。')
  }
  return sparklineCellAddress(actualRow, actualColumn)
}
export function sheetSparklineUiInput(raw: unknown = {}): SheetSparklineUiInput {
  plain(raw, fields)
  const input = raw as SheetSparklineUiInput
  for (const key of ['unitId', 'sheetId', 'subUnitId', 'hostId', 'groupId', 'expectedUserId'] as const) {
    const value = input[key]
    if (value !== undefined && (typeof value !== 'string' || !value.trim())) throw new TypeError(`迷你图 ${key} 无效。`)
  }
  if (input.groupId === '*' || input.sheetId !== undefined && input.subUnitId !== undefined && input.sheetId !== input.subUnitId
    || input.range !== undefined && input.ranges !== undefined) throw new TypeError('迷你图目标不明确。')
  for (const version of [input.expectedRevision, input.expectedHistoryGeneration]) {
    if (version !== undefined && (!Number.isSafeInteger(version) || version < 0)) throw new RangeError('迷你图版本无效。')
  }
  if (input.primary !== undefined) sparklinePrimaryAddress(input.primary)
  if (input.range !== undefined) { plain(input.range, rangeFields); validateRange(input.range) }
  if (input.ranges !== undefined) {
    const ranges = input.ranges
    if (!Array.isArray(ranges) || !ranges.length || ranges.length > 10000 || Object.getOwnPropertySymbols(ranges).length
      || Object.getOwnPropertyNames(ranges).length !== ranges.length + 1) throw new RangeError('迷你图选区无效。')
    for (let i = 0; i < ranges.length; i++) {
      const descriptor = Object.getOwnPropertyDescriptor(ranges, i)
      if (!descriptor?.enumerable || !('value' in descriptor)) throw new TypeError('迷你图区域需要普通数据。')
      plain(descriptor.value, rangeFields); validateRange(descriptor.value)
    }
  }
  return input
}
function findHost(api: OfficeStudio, unitId: string, input: SheetSparklineUiInput): Owner | undefined {
  const active = [...bindings.get(api)?.owners ?? []].filter(owner => owner.unitId === unitId && owner.active())
  if (input.hostId !== undefined) return active.find(owner => owner.id === input.hostId)
  if (active.length === 1) return active[0]
  const focused = active.filter(owner => owner.focused())
  return focused.length === 1 ? focused[0] : undefined
}
export function captureSheetSparklineUiCommandTarget(api: OfficeStudio, command: SheetSparklineUiCommand, raw: unknown) {
  const input = sheetSparklineUiInput(raw), signature = workbookCommandParamsSignature(input)
  const unitId = input.unitId ?? api.activeWorkbookId, navigation = api.workbenchNavigationGeneration, user = api.currentUserId
  const model = unitId ? api.getWorkbookModel(unitId) : undefined, sheetId = model?.activeSheetId
  const owner = unitId ? findHost(api, unitId, input) : undefined, key = owner?.selectionKey()
  const revision = unitId ? api.getWorkbookRevision(unitId) : undefined
  const generation = unitId && model ? api.editor.history.captureSavepoint(unitId).generation : undefined
  const available = () => !!unitId && !!model && !!sheetId && !!owner && api.activeWorkbookId === unitId
    && api.editor.state.activeKind === 'workbook' && (input.subUnitId ?? input.sheetId ?? sheetId) === sheetId
    && (input.expectedUserId ?? user) === user && (input.expectedRevision ?? revision) === revision
    && (input.expectedHistoryGeneration ?? generation) === generation && !api.getCommandDisabledReasons(command, unitId).length && owner.canOpen()
  const ready = available()
  return { unitId: unitId ?? undefined, ready, owner, input, assertCurrent() {
    workbookCommandGuard(raw)?.()
    if (api.isDisposed || workbookCommandParamsSignature(sheetSparklineUiInput(raw)) !== signature
      || api.workbenchNavigationGeneration !== navigation || api.currentUserId !== user || api.activeWorkbookId !== unitId
      || unitId && (api.getWorkbookModel(unitId) !== model || model?.activeSheetId !== sheetId || api.getWorkbookRevision(unitId) !== revision
        || model && api.editor.history.captureSavepoint(unitId).generation !== generation || findHost(api, unitId, input) !== owner)
      || owner?.selectionKey() !== key || available() !== ready) throw new Error('迷你图参数、选区、工作台或权限已更改。')
  } }
}
export function bindSheetSparklineUiHost(api: OfficeStudio, unitId: string, host: SheetSparklineUiHost): Disposable {
  if (api.isDisposed || !unitId.trim() || !host.id.trim()) throw new Error('迷你图工作台无效。')
  let state = bindings.get(api)
  if (!state) {
    const owners = new Set<Owner>(), registrations: Disposable[] = []
    try {
      for (const command of [SHEET_SPARKLINE_OPEN_PANEL, SHEET_SPARKLINE_OPEN_SELECTOR] as const) {
        registrations.push(api.registerCommand<SheetSparklineUiInput, boolean>(command, raw => {
          const target = captureSheetSparklineUiCommandTarget(api, command, raw)
          if (!target.ready || !target.owner || !owners.has(target.owner)) return false
          target.assertCurrent()
          return target.owner.open(command, target.input)
        }, { asynchronous: false }))
      }
    } catch (error) { for (const item of registrations) item.dispose(); throw error }
    state = { owners, registrations }
    bindings.set(api, state)
  }
  const { owners, registrations } = state
  if ([...owners].some(owner => owner.unitId === unitId && owner.id === host.id)) throw new Error('迷你图工作台已注册。')
  const owner = { ...host, unitId }
  owners.add(owner)
  return { dispose() {
    if (!owners.delete(owner) || owners.size) return
    bindings.delete(api)
    for (const item of registrations) item.dispose()
  } }
}
