import type { OfficeStudio } from './office-studio.ts'
import type { CellScalar } from '../domain/model.ts'
import type { Disposable } from './events.ts'
import { applyCellValue } from './model-utils.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'
import { assertNativeCellEdit, nativeRangeHasLocked } from '../features/sheet-protection/sheet-native-capabilities.ts'
import { sheetFormulaSpillRanges } from '../features/sheet-workbench/sheet-formula-spill-protection.ts'
import { sheetRangesIntersect } from '../features/sheet-workbench/sheet-range-command.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { prepareLegacyQueryRows, requireLegacyQueryRefreshTarget, sameLegacyQueryTarget, sheetLegacyQueryTargets,
  type SheetLegacyQueryTarget } from '../features/sheet-workbench/sheet-legacy-queries.ts'

export const OPEN_SHEET_LEGACY_QUERY_OPERATION = 'sheet.operation.open-legacy-queries'
export const SHEET_LEGACY_QUERY_COMMANDS = { read: 'sheet.command.list-legacy-queries', refresh: 'sheet.command.refresh-legacy-query' } as const
export interface SheetLegacyQueryScope { unitId: string; sheetId: string }
export interface SheetLegacyQueryRefreshInput extends SheetLegacyQueryScope { name: string; expectedRevision?: number }
export interface SheetLegacyQueryRequest extends SheetLegacyQueryScope {
  /** Untrusted document identity only; the host must use its own explicit source allowlist. */
  name: string
  userId: string
  rowLimit: number
  columnCount: number
  signal: AbortSignal
}
/** Called only on explicit refresh. No URL, connection string, query text or credentials are passed. */
export type SheetLegacyQueryProvider = (request: Readonly<SheetLegacyQueryRequest>) => Promise<readonly (readonly CellScalar[])[] | null>
const signals = new WeakMap<SheetLegacyQueryRefreshInput, AbortSignal>()
export function withLegacyQuerySignal(input: SheetLegacyQueryRefreshInput, signal: AbortSignal | undefined): SheetLegacyQueryRefreshInput {
  if (signal) signals.set(input, signal)
  return input
}

function scope(api: OfficeStudio, input: SheetLegacyQueryScope) {
  if (!input || typeof input.unitId !== 'string' || typeof input.sheetId !== 'string') throw new TypeError('无效的查询工作表。')
  const { unitId, sheetId } = input, workbook = api.getWorkbookModel(unitId), sheet = workbook?.sheets.find(item => item.id === sheetId)
  if (!workbook || !sheet || api.isDisposed) throw new Error('查询的工作表已关闭。')
  api.assertContentReadAllowed(unitId); api.assertCanViewWorksheet(unitId, sheetId)
  return { unitId, sheetId, workbook, sheet }
}

export function listSheetLegacyQueries(api: OfficeStudio, input: SheetLegacyQueryScope): SheetLegacyQueryTarget[] {
  const { unitId, sheetId, workbook, sheet } = scope(api, input)
  return sheetLegacyQueryTargets(workbook, sheet).filter(target => {
    if (!target.range) return true
    try { api.assertCanViewRange(unitId, sheetId, target.range); return true } catch { return false }
  })
}

export function canRefreshSheetLegacyQuery(api: OfficeStudio, input: SheetLegacyQueryRefreshInput): boolean {
  if (api.isReadOnly || !api.sheetLegacyQueryProvider) return false
  try {
    const { unitId, sheetId, workbook, sheet } = scope(api, input)
    const { range } = requireLegacyQueryRefreshTarget(workbook, sheet, input.name)
    api.assertContentEditAllowed(unitId); api.assertCanEditWorksheet(unitId, sheetId)
    api.assertCanViewRange(unitId, sheetId, range); api.assertCanEditRange(unitId, sheetId, range)
    return true
  } catch { return false }
}

function untilAborted<T>(signal: AbortSignal, run: () => Promise<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    const abort = () => reject(signal.reason)
    signal.addEventListener('abort', abort, { once: true })
    Promise.resolve().then(() => { signal.throwIfAborted(); return run() }).then(value => {
      signal.removeEventListener('abort', abort); resolve(value)
    }, error => { signal.removeEventListener('abort', abort); reject(error) })
  })
}

export function registerSheetLegacyQueryCommands(api: OfficeStudio): Disposable {
  const tasks = new Map<AbortController, string>()
  const disposed = api.events.addEvent('WorkbookDisposed', ({ workbookId }) => {
    for (const [controller, owner] of tasks) if (owner === workbookId) controller.abort()
  })
  const read = api.registerCommand<SheetLegacyQueryScope, SheetLegacyQueryTarget[]>(SHEET_LEGACY_QUERY_COMMANDS.read, input => listSheetLegacyQueries(api, input))
  const refresh = api.registerCommand<SheetLegacyQueryRefreshInput, boolean>(SHEET_LEGACY_QUERY_COMMANDS.refresh, async input => {
    const { unitId, sheetId, workbook, sheet } = scope(api, input)
    if (typeof input.name !== 'string' || !input.name.trim() || input.name.length > 1024
      || input.expectedRevision !== undefined && (!Number.isSafeInteger(input.expectedRevision) || input.expectedRevision < 0)) throw new TypeError('无效的查询刷新请求。')
    const provider = api.sheetLegacyQueryProvider
    if (!provider) throw new Error('没有为此实例配置受信任的查询数据源。')
    const { name, expectedRevision } = input, query = requireLegacyQueryRefreshTarget(workbook, sheet, name), { range } = query
    const guard = workbookCommandGuard(input), external = signals.get(input), controller = new AbortController()
    const revision = api.getWorkbookRevision(unitId), userId = api.currentUserId, generation = api.editor.history.captureSavepoint(unitId).generation
    const protection = api.getWorkbookProtectionPermissionGeneration(unitId)
    const cancel = () => controller.abort(external?.reason)
    const check = () => {
      external?.throwIfAborted(); controller.signal.throwIfAborted(); guard?.()
      if (api.isDisposed || api.isReadOnly || api.sheetLegacyQueryProvider !== provider || api.currentUserId !== userId || api.getWorkbookRevision(unitId) !== revision
        || api.getWorkbookModel(unitId) !== workbook || api.editor.history.captureSavepoint(unitId).generation !== generation
        || api.getWorkbookProtectionPermissionGeneration(unitId) !== protection || expectedRevision !== undefined && expectedRevision !== revision
        || input.unitId !== unitId || input.sheetId !== sheetId || input.name !== name || input.expectedRevision !== expectedRevision) {
        throw new Error('查询目标、权限或工作簿版本已更改，未写入结果。')
      }
      api.assertContentReadAllowed(unitId); api.assertContentEditAllowed(unitId); api.assertCanEditWorksheet(unitId, sheetId)
      api.assertCanViewRange(unitId, sheetId, range); api.assertCanEditRange(unitId, sheetId, range)
      if (!sameLegacyQueryTarget(requireLegacyQueryRefreshTarget(workbook, sheet, name), query)) throw new Error('查询的命名区域已更改。')
    }
    check()
    if (sheetFormulaSpillRanges(sheet).some(array => sheetRangesIntersect(array, range))) {
      throw new Error('查询结果区与数组公式重叠。')
    }
    if (sheet.nativeProtection?.flags.sheet === true && nativeRangeHasLocked(workbook, sheet, range)) {
      const access = api.nativeEditableRangeAccess(unitId)
      for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startCol; col <= range.endCol; col++) {
        assertNativeCellEdit(workbook, sheet, row, col, access)
      }
    }
    tasks.set(controller, unitId); external?.addEventListener('abort', cancel, { once: true })
    const timeout = setTimeout(() => controller.abort(new DOMException('查询数据源响应超时。', 'TimeoutError')), 30_000)
    try {
      const result = await untilAborted(controller.signal, () => provider(Object.freeze({ unitId, sheetId, name: query.name, userId,
        rowLimit: range.endRow - range.startRow + 1, columnCount: range.endCol - range.startCol + 1, signal: controller.signal })))
      check()
      if (result === null) return false
      const rows = prepareLegacyQueryRows(result, range)
      const changed = await api.commitWorkbookWithValidation(unitId, '刷新旧版查询表', candidate => {
        check()
        const target = candidate.sheets.find(item => item.id === sheetId)!
        for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startCol; col <= range.endCol; col++) {
          const address = `${row}:${col}`, before = target.cells[address], value = rows[row - range.startRow]?.[col - range.startCol] ?? null
          if (!before && value === null || before && !before.formula && !before.richText && !before.image && !before.hyperlink && before.value === value) continue
          if (before?.image) throw new Error('查询数据不能覆盖单元格中的图像。')
          const after = applyCellValue(before, row, col, { v: value }, candidate, target)
          delete after.hyperlink
          target.cells[address] = after
        }
      }, async (candidate, active) => {
        active.assertCurrent()
        assertSheetRangeChangedValuesValid(sheet, candidate, sheetId, { userId, region: api.regionalSettings.region.value })
      }, { expectedRevision: revision, expectedHistoryGeneration: generation, preserveStyleInheritance: true,
        signal: controller.signal, assertCurrent: check })
      if (changed) {
        const published = api.getWorkbookModel(unitId)
        api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: unitId, sheetId, ranges: [{ unitId, sheetId,
          startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }] }),
        () => api.currentUserId === userId && api.getWorkbookModel(unitId) === published && api.getWorkbookRevision(unitId) === revision + 1)
      }
      return changed
    } finally { clearTimeout(timeout); tasks.delete(controller); external?.removeEventListener('abort', cancel) }
  }, { asynchronous: true })
  return { dispose: () => { for (const controller of tasks.keys()) controller.abort(); tasks.clear(); disposed.dispose(); read.dispose(); refresh.dispose() } }
}
