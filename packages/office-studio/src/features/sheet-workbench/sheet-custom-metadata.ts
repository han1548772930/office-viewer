import { SheetAxes, isSheetAxis, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import { createCell, type CellRange, type SpreadsheetCell, type SpreadsheetSheet, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { assertSheetCommandRanges } from './sheet-range-command.ts'
import { assertSheetRangeWork } from './sheet-range-execution.ts'
import type { SheetDataQueryAccess } from './sheet-data-region.ts'

export type SheetCustomMetadataValue = null | string | number | boolean | SheetCustomMetadataValue[] | { [key: string]: SheetCustomMetadataValue }
export type SheetCustomMetadata = Record<string, SheetCustomMetadataValue> | null
export type SheetCustomMetadataAxis = SheetAxis
type MetadataSheet = Pick<SpreadsheetSheet, 'rowCount' | 'columnCount' | 'metadata'>
type MetadataCellSheet = MetadataSheet & Pick<SpreadsheetSheet, 'cells'>
const MAX_METADATA_BYTES = 64 * 1024 * 1024
const invalid = () => new TypeError('CUSTOM_METADATA_INVALID: 自定义元数据必须是可保存的普通对象、null 或明确的清除值。')
const object = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)

/** CustomData is opaque to the editor; reject values that JSON persistence would silently erase or change. */
export function normalizeSheetCustomMetadata(value: unknown): SheetCustomMetadata | undefined {
  if (value === undefined) return undefined
  if (value !== null && !object(value)) throw invalid()
  const active = new Set<object>()
  let nodes = 0, bytes = 0
  const clone = (item: unknown, depth: number): SheetCustomMetadataValue => {
    if (++nodes > 1_000_000 || depth > 64) throw new RangeError('CUSTOM_METADATA_BUDGET: 自定义元数据的深度或条目超过内存预算。')
    bytes += typeof item === 'string' ? item.length * 2 : 16
    if (bytes > MAX_METADATA_BYTES) throw new RangeError('CUSTOM_METADATA_BUDGET: 自定义元数据超过内存预算。')
    if (item === null || typeof item === 'string' || typeof item === 'boolean') return item
    if (typeof item === 'number' && Number.isFinite(item)) return Object.is(item, -0) ? 0 : item
    if (!object(item) && !Array.isArray(item)) throw invalid()
    if (Object.getOwnPropertySymbols(item).length || active.has(item)) throw invalid()
    const descriptors = Object.getOwnPropertyDescriptors(item)
    active.add(item)
    try {
      if (Array.isArray(item)) {
        if (Object.keys(item).length !== item.length || Object.keys(descriptors).some(key => key !== 'length' && !/^(0|[1-9]\d*)$/.test(key))) throw invalid()
        const result: SheetCustomMetadataValue[] = []
        for (let index = 0; index < item.length; index++) {
          const descriptor = descriptors[index]
          if (!descriptor || !descriptor.enumerable || !('value' in descriptor)) throw invalid()
          result.push(clone(descriptor.value, depth + 1))
        }
        return result
      }
      if (Object.getPrototypeOf(item) !== Object.prototype && Object.getPrototypeOf(item) !== null) throw invalid()
      const entries: Array<[string, SheetCustomMetadataValue]> = []
      for (const key of Object.keys(descriptors).sort()) {
        const descriptor = descriptors[key]!
        if (!descriptor.enumerable || !('value' in descriptor)) throw invalid()
        bytes += key.length * 2
        entries.push([key, clone(descriptor.value, depth + 1)])
      }
      return Object.fromEntries(entries)
    } finally { active.delete(item) }
  }
  return clone(value, 0) as SheetCustomMetadata
}

export function normalizeSheetCustomMetadataField(source: Record<string, unknown> | undefined, key = 'custom'): SheetCustomMetadata | undefined {
  if (source === undefined) return undefined
  const descriptor = Object.getOwnPropertyDescriptor(source, key)
  if (!descriptor) return undefined
  if (!descriptor.enumerable || !('value' in descriptor)) throw invalid()
  return normalizeSheetCustomMetadata(descriptor.value)
}

/** Validate opaque author fields before a generic JSON snapshot clone could erase functions/undefined or coerce non-finite numbers. */
export function assertWorkbookSheetCustomMetadata(workbook: Pick<WorkbookModel, 'sheets'>): void {
  for (const sheet of workbook.sheets) {
    normalizeSheetCustomMetadataField(sheet.metadata, 'publicCustomMetadata')
    for (const cell of Object.values(sheet.cells ?? {})) normalizeSheetCustomMetadataField(cell.metadata, 'publicCustomMetadata')
    for (const axis of ['row', 'column'] as const) sheetPublicAxisCustomMetadata(sheet, axis)
  }
}

function assertExtent(sheet: MetadataSheet): asserts sheet is MetadataSheet & { rowCount: number; columnCount: number } {
  if (typeof sheet.rowCount !== 'number' || typeof sheet.columnCount !== 'number' || !Number.isSafeInteger(sheet.rowCount) || sheet.rowCount < 1 || sheet.rowCount > 1_048_576
    || !Number.isSafeInteger(sheet.columnCount) || sheet.columnCount < 1 || sheet.columnCount > 16_384) throw new RangeError('自定义元数据的工作表尺寸无效。')
}
function checkedRange(sheet: MetadataSheet, range: CellRange): CellRange {
  assertExtent(sheet); assertSheetCommandRanges([range])
  if (range.endRow >= sheet.rowCount || range.endCol >= sheet.columnCount) throw new RangeError('自定义元数据范围超出工作表。')
  return { startRow: range.startRow, endRow: range.endRow, startCol: range.startCol, endCol: range.endCol }
}
export function sheetCustomMetadataScope(sheet: MetadataSheet, axis?: SheetCustomMetadataAxis, index?: number): CellRange {
  assertExtent(sheet)
  if (axis === undefined) return { startRow: 0, endRow: sheet.rowCount - 1, startCol: 0, endCol: sheet.columnCount - 1 }
  if (!isSheetAxis(axis) || !Number.isSafeInteger(index) || index! < 0
    || index! >= (axis === SheetAxes.Row ? sheet.rowCount : sheet.columnCount)) throw new RangeError('自定义元数据的行列索引无效。')
  return axis === SheetAxes.Row ? { startRow: index!, endRow: index!, startCol: 0, endCol: sheet.columnCount - 1 }
    : { startRow: 0, endRow: sheet.rowCount - 1, startCol: index!, endCol: index! }
}
function current(access: SheetDataQueryAccess): void { access.signal?.throwIfAborted(); access.assertCurrent?.() }
function readable(access: SheetDataQueryAccess, range: CellRange): void {
  current(access); access.assertReadable?.({ ...range }); current(access)
}
function equal(left: unknown, right: SheetCustomMetadata | undefined): boolean {
  return JSON.stringify(normalizeSheetCustomMetadata(left)) === JSON.stringify(right)
}
function readCellCustom(cell: SpreadsheetCell | undefined): SheetCustomMetadata {
  return normalizeSheetCustomMetadataField(cell?.metadata, 'publicCustomMetadata') ?? null
}

export function sheetCustomMetadata(sheet: MetadataSheet, access: SheetDataQueryAccess = {}): SheetCustomMetadata | undefined {
  readable(access, sheetCustomMetadataScope(sheet))
  const result = normalizeSheetCustomMetadataField(sheet.metadata, 'publicCustomMetadata')
  current(access)
  return result
}
export function sheetAxisCustomMetadata(sheet: MetadataSheet, axis: SheetCustomMetadataAxis, index: number,
  access: SheetDataQueryAccess = {}): SheetCustomMetadata | undefined {
  readable(access, sheetCustomMetadataScope(sheet, axis, index))
  const archive = sheet.metadata?.publicAxisData, sources = object(archive) ? archive[axis === SheetAxes.Row ? 'rowData' : 'columnData'] : undefined
  const entry = object(sources) ? sources[index] : undefined
  const result = normalizeSheetCustomMetadataField(object(entry) ? entry : undefined)
  current(access)
  return result
}
/** Custom fields project independently of canonical sizes/styles, so stale imported geometry cannot override current axes. */
export function sheetPublicAxisCustomMetadata(sheet: MetadataSheet, axis: SheetCustomMetadataAxis): Record<string, { custom: SheetCustomMetadata }> {
  if (!isSheetAxis(axis)) throw new TypeError('自定义元数据的行列方向无效。')
  const archive = sheet.metadata?.publicAxisData, sources = object(archive) ? archive[axis === SheetAxes.Row ? 'rowData' : 'columnData'] : undefined
  const result: Record<string, { custom: SheetCustomMetadata }> = {}
  if (!object(sources)) return result
  for (const [key, value] of Object.entries(sources)) {
    const index = Number(key)
    if (key !== `${index}` || !Number.isSafeInteger(index) || index < 0 || index >= (axis === SheetAxes.Row ? 1_048_576 : 16_384)) throw new RangeError('公开自定义元数据行列坐标无效。')
    if (!object(value)) throw invalid()
    const custom = normalizeSheetCustomMetadataField(value)
    if (custom !== undefined) result[key] = { custom }
  }
  return result
}
export function sheetCellCustomMetadata(sheet: MetadataCellSheet, row: number, column: number,
  access: SheetDataQueryAccess = {}): SheetCustomMetadata {
  readable(access, checkedRange(sheet, { startRow: row, endRow: row, startCol: column, endCol: column }))
  const result = readCellCustom(sheet.cells[`${row}:${column}`])
  current(access)
  return result
}
export function sheetRangeCustomMetadata(sheet: MetadataCellSheet, range: CellRange, access: SheetDataQueryAccess = {}): SheetCustomMetadata[][] {
  const target = checkedRange(sheet, range)
  readable(access, target)
  assertSheetRangeWork((target.endRow - target.startRow + 1) * (target.endCol - target.startCol + 1), 250_000, '自定义元数据矩阵超过当前查询预算。')
  const result: SheetCustomMetadata[][] = []
  let bytes = 0
  for (let row = target.startRow; row <= target.endRow; row++) {
    const entries: SheetCustomMetadata[] = []
    for (let col = target.startCol; col <= target.endCol; col++) {
      const value = readCellCustom(sheet.cells[`${row}:${col}`])
      bytes += JSON.stringify(value).length * 2
      assertSheetRangeWork(bytes, MAX_METADATA_BYTES, '自定义元数据查询超过当前内存预算。', 'bytes')
      entries.push(value)
    }
    result.push(entries); current(access)
  }
  current(access)
  return result
}

/** These setters run on a candidate model. Each payload is detached before any source field is changed. */
export function applySheetCustomMetadata(sheet: MetadataSheet, value: unknown): boolean {
  const custom = normalizeSheetCustomMetadata(value)
  if (equal(normalizeSheetCustomMetadataField(sheet.metadata, 'publicCustomMetadata'), custom)) return false
  const metadata = { ...sheet.metadata }
  if (custom === undefined) delete metadata.publicCustomMetadata
  else metadata.publicCustomMetadata = custom
  sheet.metadata = metadata
  return true
}
export function normalizeSheetAxisCustomMetadata(sheet: MetadataSheet, axis: SheetCustomMetadataAxis,
  customs: unknown): Array<{ index: number; custom: SheetCustomMetadata | undefined }> {
  assertExtent(sheet)
  if (!isSheetAxis(axis)) throw new TypeError('自定义元数据的行列方向无效。')
  if (!object(customs) || ![Object.prototype, null].includes(Object.getPrototypeOf(customs)) || Object.getOwnPropertySymbols(customs).length) throw invalid()
  const result: Array<{ index: number; custom: SheetCustomMetadata | undefined }> = []
  for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(customs))) {
    const index = Number(key)
    if (!descriptor.enumerable || !('value' in descriptor) || key !== `${index}`) throw invalid()
    sheetCustomMetadataScope(sheet, axis, index)
    result.push({ index, custom: normalizeSheetCustomMetadata(descriptor.value) })
  }
  return result
}
export function applySheetAxisCustomMetadata(sheet: MetadataSheet, axis: SheetCustomMetadataAxis, customs: unknown): boolean {
  const entries = normalizeSheetAxisCustomMetadata(sheet, axis, customs)
  const archive = sheet.metadata?.publicAxisData, existing = object(archive) ? archive : {}
  const key = axis === SheetAxes.Row ? 'rowData' : 'columnData', sources = existing[key], next: Record<string, unknown> = object(sources) ? { ...sources } : {}
  let changed = false
  for (const { index, custom } of entries) {
    const source = next[index], entry = object(source) ? source : {}
    if (equal(normalizeSheetCustomMetadataField(entry), custom)) continue
    const replacement = { ...entry }
    if (custom === undefined) delete replacement.custom
    else replacement.custom = custom
    if (Object.keys(replacement).length) next[index] = replacement
    else delete next[index]
    changed = true
  }
  if (changed) sheet.metadata = { ...sheet.metadata, publicAxisData: { ...existing, [key]: next } }
  return changed
}

function metadataWrapper(value: unknown): SheetCustomMetadata {
  if (!object(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value)) || Object.getOwnPropertySymbols(value).length) throw invalid()
  const descriptors = Object.getOwnPropertyDescriptors(value), custom = descriptors.custom
  if (Object.keys(descriptors).length !== 1 || !custom?.enumerable || !('value' in custom) || custom.value === undefined) throw invalid()
  return normalizeSheetCustomMetadata(custom.value)!
}
export function normalizeSheetRangeCustomMetadata(range: CellRange, value: unknown): SheetCustomMetadata | SheetCustomMetadata[][] {
  assertSheetCommandRanges([range])
  const height = range.endRow - range.startRow + 1, width = range.endCol - range.startCol + 1
  assertSheetRangeWork(height * width, 250_000, '自定义元数据写入超过当前单元格预算。')
  if (!Array.isArray(value)) return metadataWrapper(value)
  if (value.length !== height) throw new RangeError('自定义元数据矩阵的高度与范围不匹配。')
  const result: SheetCustomMetadata[][] = []
  let bytes = 0
  for (let row = 0; row < height; row++) {
    const input: unknown = value[row]
    if (!Array.isArray(input) || input.length !== width) throw new RangeError('自定义元数据矩阵的宽度与范围不匹配。')
    const entries: SheetCustomMetadata[] = []
    for (let column = 0; column < width; column++) {
      const custom = metadataWrapper(input[column])
      bytes += JSON.stringify(custom).length * 2
      assertSheetRangeWork(bytes, MAX_METADATA_BYTES, '自定义元数据写入超过当前内存预算。', 'bytes')
      entries.push(custom)
    }
    result.push(entries)
  }
  return result
}
export function applySheetRangeCustomMetadata(sheet: MetadataCellSheet, range: CellRange, value: unknown): boolean {
  const target = checkedRange(sheet, range)
  const count = (target.endRow - target.startRow + 1) * (target.endCol - target.startCol + 1)
  assertSheetRangeWork(count, 250_000, '自定义元数据写入超过当前单元格预算。')
  const custom = normalizeSheetRangeCustomMetadata(target, value)
  const bytes = JSON.stringify(custom).length * 2 * (Array.isArray(custom) ? 1 : count)
  assertSheetRangeWork(bytes, MAX_METADATA_BYTES, '自定义元数据写入超过当前内存预算。', 'bytes')
  const updates: Array<[string, SpreadsheetCell]> = []
  for (let row = target.startRow; row <= target.endRow; row++) for (let column = target.startCol; column <= target.endCol; column++) {
    const data = Array.isArray(custom) ? custom[row - target.startRow]![column - target.startCol]! : custom
    const key = `${row}:${column}`, cell = sheet.cells[key]
    if (cell && equal(normalizeSheetCustomMetadataField(cell.metadata, 'publicCustomMetadata'), data)) continue
    const next = cell ? { ...cell } : createCell(row, column, null)
    next.metadata = { ...cell?.metadata, publicCustomMetadata: cloneModel(data) }
    updates.push([key, next])
  }
  for (const [key, cell] of updates) sheet.cells[key] = cell
  return updates.length > 0
}
