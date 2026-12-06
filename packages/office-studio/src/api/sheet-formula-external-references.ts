import type { OfficeStudio } from './office-studio.ts'
import { watch } from 'vue'
import type { Disposable } from './events.ts'
import { grantedSheetFormulaReferenceSources } from './sheet-formula-reference-source-grants.ts'
import type { CellRange, SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../domain/model.ts'
import { readOfficeEmbeddedSheetTab } from '../domain/office-embedded-anchor.ts'
import { WORKBOOK_EXTERNAL_CACHE_CELLS, WORKBOOK_EXTERNAL_LINK_LIMIT, type WorkbookExternalCell } from '../domain/sheet-external-links.ts'
import { readChartSheet } from '../features/charts/chart-sheet-model.ts'
import { canNativeRangeSelect, nativeFormulaHidden, nativeFormulaValueOnly } from '../features/sheet-protection/sheet-native-capabilities.ts'
import { canViewProtectedRanges } from '../features/sheet-protection/range-protection.ts'
import { sheetRangeContainsCell, sheetRangesIntersect } from '../features/sheet-workbench/sheet-range-command.ts'
import { externalWorkbookCacheCell } from '../features/sheet-workbench/sheet-external-link-service.ts'
import { prepareSheetExternalFormula, sheetExternalFormulaFilename, sheetExternalFormulaRangeContains,
  type SheetExternalFormulaRange } from '../features/sheet-workbench/sheet-formula-external-reference.ts'
import type { SheetCellInputCommandInput } from '../features/sheet-workbench/sheet-cell-input-command.ts'
import { toExcelWorkbookViewAsync } from '../services/excelViewAdapter.ts'
import { workbookPreparationSlice } from '../services/workbook-preparation-slice.ts'

type SourceGuard = { studio: OfficeStudio; targetId: string; assertCurrent(range: CellRange): void; onInvalidated(callback: () => void): Disposable }
interface SheetExternalFormulaSource {
  id: string
  studio: OfficeStudio
  unitId: string
  workbook: WorkbookModel
  filename: string
  assertCurrent?(): void
  onInvalidated?(callback: () => void): Disposable
}
const guards = new WeakMap<SheetExternalFormulaRange, SourceGuard>()
const commandPicks = new WeakMap<object, readonly SheetExternalFormulaRange[]>()

function workbookFilename(workbook: WorkbookModel): string | undefined {
  try { return sheetExternalFormulaFilename(workbook.name) } catch { return undefined }
}

export function sheetExternalFormulaSourceSheets(studio: OfficeStudio, workbook: WorkbookModel): SpreadsheetSheet[] {
  try {
    studio.assertContentReadAllowed(workbook.id!)
    studio.assertCanCopyContent(workbook.id!)
  } catch { return [] }
  return workbook.sheets.filter(sheet => {
    if (sheet.visible === false || readChartSheet(sheet) || readOfficeEmbeddedSheetTab(sheet.metadata)) return false
    try { studio.assertCanViewWorksheet(workbook.id!, sheet.id); return true } catch { return false }
  })
}

export function sheetExternalFormulaSources(studio: OfficeStudio, targetId: string): SheetExternalFormulaSource[] {
  if (studio.isDisposed) return []
  const liveSources = [...studio.getWorkbookIds().map(id => ({ id, studio, unitId: id })),
    ...grantedSheetFormulaReferenceSources(studio, targetId)]
  const candidates = liveSources.flatMap(source => {
    const workbook = source.studio.getWorkbookModel(source.unitId), filename = workbook && workbookFilename(workbook)
    return workbook && filename ? [{ ...source, workbook, filename }] : []
  })
  const filenames = new Map<string, number>(), ids = new Map<string, number>()
  for (const { id, filename } of candidates) {
    const key = filename.toLowerCase()
    filenames.set(key, (filenames.get(key) ?? 0) + 1)
    ids.set(id, (ids.get(id) ?? 0) + 1)
  }
  return candidates.filter(source => (source.studio !== studio || source.unitId !== targetId)
    && ids.get(source.id) === 1 && filenames.get(source.filename.toLowerCase()) === 1
    && sheetExternalFormulaSourceSheets(source.studio, source.workbook).length)
}

export async function readSheetExternalFormulaPreview(workbook: WorkbookModel, sheet: SpreadsheetSheet, userId: string, check: () => void) {
  const preview = { ...sheet, cellNotes: undefined, cellThreads: undefined, backgroundImage: undefined,
    images: undefined, shapes: undefined, drawingState: undefined, conditionalFormats: undefined }
  const hidden = sheet.rangeProtectionRules?.flatMap(rule => canViewProtectedRanges({ rangeProtectionRules: [rule] }, rule.ranges, userId) ? [] : rule.ranges) ?? []
  const unreadable = [...hidden, ...sheet.mergedRanges.filter(merge => hidden.some(range => sheetRangesIntersect(range, merge)))]
  const nativeProtected = sheet.nativeProtection?.flags.sheet === true
  if (unreadable.length || nativeProtected) {
    const slice = workbookPreparationSlice({ check })
    const cells: SpreadsheetSheet['cells'] = {}
    for (const key in sheet.cells) {
      if (!Object.hasOwn(sheet.cells, key)) continue
      const cell = sheet.cells[key]!
      if (!unreadable.some(range => sheetRangeContainsCell(range, cell.row, cell.col))) {
        cells[key] = nativeProtected && nativeFormulaHidden(workbook, sheet, cell.row, cell.col) ? nativeFormulaValueOnly(cell) : cell
      }
      if (slice.shouldYield()) await slice.yield()
    }
    slice.check()
    preview.cells = cells
  }
  const result = await toExcelWorkbookViewAsync({ ...workbook, sheets: [preview], activeSheetId: sheet.id, charts: [] }, { check })
  return result.sheets[0]
}

function assertCanSelectSheetExternalFormulaRange(studio: OfficeStudio, workbook: WorkbookModel, sheet: SpreadsheetSheet, range: CellRange): void {
  if (studio.getWorkbookModel(workbook.id!) !== workbook || !workbook.sheets.includes(sheet)) throw new Error('源工作簿已改变，请重新选取。')
  studio.assertContentReadAllowed(workbook.id!)
  studio.assertCanCopyContent(workbook.id!)
  studio.assertCanViewRange(workbook.id!, sheet.id, range)
  if (!canNativeRangeSelect(workbook, sheet, range)
    || sheet.nativeProtection?.flags.sheet === true && sheet.mergedRanges.some(merge => sheetRangesIntersect(merge, range)
      && !canNativeRangeSelect(workbook, sheet, merge))) throw new Error('源工作表保护限制了区域选择。')
}

export function canSelectSheetExternalFormulaRange(studio: OfficeStudio, workbook: WorkbookModel, sheet: SpreadsheetSheet, range: CellRange): boolean {
  try { assertCanSelectSheetExternalFormulaRange(studio, workbook, sheet, range); return true } catch { return false }
}

/** The selected author model owns the scalar cache. Capture only the viewable
 * range, yield while visiting sparse cells and drop the result on close/reopen. */
export async function captureSheetExternalFormulaRange(studio: OfficeStudio, targetId: string, sourceId: string, sheetId: string,
  currentRange: CellRange, check: () => void = () => {}): Promise<SheetExternalFormulaRange> {
  const target = studio.getWorkbookModel(targetId), targetUserId = studio.currentUserId
  if (studio.isDisposed || !target) throw new Error('目标工作簿已关闭，请重新选取。')
  const targetRevision = studio.getWorkbookRevision(targetId), targetHistory = studio.editor.history.captureSavepoint(targetId)
  const targetHistoryOwner = studio.editor.history.units[targetId]
  const assertTargetCurrent = () => {
    if (studio.isDisposed || studio.currentUserId !== targetUserId || studio.getWorkbookModel(targetId) !== target
      || studio.getWorkbookRevision(targetId) !== targetRevision || studio.editor.history.units[targetId] !== targetHistoryOwner
      || studio.editor.history.captureSavepoint(targetId).generation !== targetHistory.generation) {
      throw new Error('外部引用的目标工作簿或用户已改变，请重新选取。')
    }
  }
  assertTargetCurrent()
  studio.assertContentReadAllowed(targetId); studio.assertContentEditAllowed(targetId)
  assertTargetCurrent()
  const available = sheetExternalFormulaSources(studio, targetId).find(item => item.id === sourceId)
  if (!available) throw new Error('源工作簿不可用、同名或没有查看权限。')
  const { studio: source, workbook, unitId } = available, userId = source.currentUserId
  const sheet = sheetExternalFormulaSourceSheets(source, workbook).find(item => item.id === sheetId)
  if (!sheet) throw new Error('源工作表不可用或没有查看权限。')
  const range = Object.freeze({ ...currentRange })
  if (![range.startRow, range.endRow, range.startCol, range.endCol].every(Number.isSafeInteger)
    || range.startRow < 0 || range.startRow > range.endRow || range.endRow >= 1_048_576
    || range.startCol < 0 || range.startCol > range.endCol || range.endCol >= 16_384) throw new RangeError('外部公式源区域无效。')
  const revision = source.getWorkbookRevision(unitId), history = source.editor.history.captureSavepoint(unitId)
  const permissionGeneration = source.getWorkbookProtectionPermissionGeneration(unitId)
  const checkSnapshot = () => {
    available.assertCurrent?.()
    const currentPermissionGeneration = source.getWorkbookProtectionPermissionGeneration(unitId)
    assertTargetCurrent()
    if (studio.isDisposed || source.isDisposed || source.currentUserId !== userId || source.getWorkbookModel(unitId) !== workbook
      || source.getWorkbookRevision(unitId) !== revision || source.editor.history.captureSavepoint(unitId).generation !== history.generation
      || currentPermissionGeneration !== permissionGeneration) throw new Error('源工作簿或权限已改变，请重新选取。')
  }
  const assertCurrent = (selected: CellRange) => {
    checkSnapshot()
    studio.assertContentReadAllowed(targetId); studio.assertContentEditAllowed(targetId)
    assertCanSelectSheetExternalFormulaRange(source, workbook, sheet, selected)
    if (!sheetExternalFormulaSources(studio, targetId).some(item => item.id === sourceId && item.studio === source && item.workbook === workbook)) {
      throw new Error('源工作簿不可用、同名或没有查看权限。')
    }
    checkSnapshot()
  }
  const slice = workbookPreparationSlice({ check: () => { check(); checkSnapshot(); source.assertContentReadAllowed(unitId) } })
  assertCurrent(range)
  const cells: WorkbookExternalCell[] = []
  let textUnits = 0
  const cache = (cell: SpreadsheetCell | undefined) => {
    if (!cell) return
    const cached = externalWorkbookCacheCell(cell)
    if (cached) {
      textUnits += cached.value?.length ?? 0
      if (cells.length >= WORKBOOK_EXTERNAL_CACHE_CELLS || textUnits > 64 * 1024 * 1024) throw new RangeError('外部工作簿缓存超出容量。')
      cells.push(Object.freeze(cached))
    }
  }
  if ((range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1) <= 4096) {
    for (let row = range.startRow; row <= range.endRow; row++) {
      for (let col = range.startCol; col <= range.endCol; col++) {
        cache(sheet.cells[`${row}:${col}`])
        if (slice.shouldYield()) await slice.yield()
      }
    }
  } else {
    for (const key in sheet.cells) {
      if (!Object.hasOwn(sheet.cells, key)) continue
      const cell = sheet.cells[key]!
      if (sheetRangeContainsCell(range, cell.row, cell.col)) cache(cell)
      if (slice.shouldYield()) await slice.yield()
    }
  }
  slice.check(); assertCurrent(range)
  const receipt = Object.freeze({ filename: available.filename, sheetName: sheet.name, range, cells: Object.freeze(cells), textUnits })
  guards.set(receipt, { studio, targetId, assertCurrent, onInvalidated: callback => {
    const listeners: Disposable[] = [
      { dispose: watch(() => source.currentUserId, callback, { flush: 'sync' }) },
      source.events.addEvent('ContentChanged', event => { if (event.kind === 'workbook' && event.unitId === unitId) callback() }),
      source.events.addEvent('ContentReadPermissionChanged', event => { if (event.unitId === unitId) callback() }),
      source.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === unitId) callback() }),
      source.events.addEvent('WorkbookOutputPermissionsChanged', event => { if (event.workbookId === unitId) callback() }),
      source.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') callback() }),
    ]
    const shared = available.onInvalidated?.(callback)
    if (shared) listeners.push(shared)
    return { dispose: () => { for (const listener of listeners) listener.dispose() } }
  } })
  return receipt
}

/** Prepared caches are command-owner data and stay out of public command events. */
export function bindSheetExternalFormulaPicks<T extends SheetCellInputCommandInput>(input: T, picks: readonly SheetExternalFormulaRange[]): T {
  if (picks.length > WORKBOOK_EXTERNAL_LINK_LIMIT) throw new RangeError('外部公式选区过多。')
  if (picks.length) commandPicks.set(input, [...picks])
  return input
}

export function prepareSheetExternalFormulaInput(studio: OfficeStudio, raw: unknown, input: SheetCellInputCommandInput, workbook: WorkbookModel) {
  const picks = raw && typeof raw === 'object' ? commandPicks.get(raw) : undefined
  if (!picks) return undefined
  const checks: Array<() => void> = [], used = new Set<SourceGuard>()
  const commit = prepareSheetExternalFormula(workbook, input.input, picks, (pick, range) => {
    const guard = guards.get(pick)
    if (guard?.studio !== studio || guard.targetId !== input.unitId || !sheetExternalFormulaRangeContains(pick.range, range)) {
      throw new Error('外部公式引用不属于当前工作台。')
    }
    const current = () => guard.assertCurrent(range)
    current(); checks.push(current); used.add(guard)
  })
  return commit && { ...commit, assertCurrent: () => { for (const check of checks) check() }, onInvalidated: (callback: () => void): Disposable => {
    const listeners = [...used].map(guard => guard.onInvalidated(callback))
    return { dispose: () => { for (const listener of listeners) listener.dispose() } }
  } }
}
