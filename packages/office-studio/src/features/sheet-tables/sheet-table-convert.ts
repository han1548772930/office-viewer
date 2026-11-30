import { createCell, type CellRange, type SheetCellStylePatch, type SheetTableModel, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { explicitSheetCellStyle } from '../sheet-workbench/sheet-style-region.ts'
import { assertSheetCommandRanges } from '../sheet-workbench/sheet-range-command.ts'
import { resolveSheetCellStyle } from '../sheet-workbench/sheet-style-inheritance.ts'
import { assertSheetTableCommandContext } from './sheet-table-create.ts'
import { requireSheetTable, type SheetTableFilterTarget } from './sheet-table-filter.ts'
import { sheetTableThemeByName } from './sheet-table-style.ts'

/** Office extension: fixed Univer v1.6.0 has no convert-to-range command. */
export const SHEET_TABLE_CONVERT_COMMAND = 'sheet.command.convert-table-to-range'
export interface SheetTableConvertInput extends SheetTableFilterTarget { maxMaterializationBytes?: number; timeoutMs?: number }
export interface SheetTableConvertTaskIdentity { requestId: string; documentId: string; baseRevision?: number; kind: 'tableConvert' }
export interface SheetTableConvertProgress extends SheetTableConvertTaskIdentity { phase: 'formatting' | 'references'; processed: number; total: number }
export interface SheetTableConvertOptions { signal?: AbortSignal; onProgress?(progress: SheetTableConvertProgress): void; assertCurrent?(): void }
export interface SheetTableConvertMetrics extends SheetTableConvertTaskIdentity { cellCount: number; createdCells: number; estimatedMaterializationBytes: number }
export interface SheetTableConvertStylePlan { workbook: WorkbookModel; sheetId: string; range: CellRange; metrics: SheetTableConvertMetrics }
export class SheetTableConvertError extends Error {
  readonly code: 'TABLE_CONVERT_STYLE_UNSUPPORTED' | 'TABLE_CONVERT_MEMORY_LIMIT' | 'TABLE_CONVERT_CANCELLED' | 'TABLE_CONVERT_TIMEOUT';
  constructor(code: 'TABLE_CONVERT_STYLE_UNSUPPORTED' | 'TABLE_CONVERT_MEMORY_LIMIT' | 'TABLE_CONVERT_CANCELLED' | 'TABLE_CONVERT_TIMEOUT', message: string) {
    super(message);
    this.code = code;
     this.name = 'SheetTableConvertError'
  }
}
const contexts = new WeakMap<object, Readonly<SheetTableConvertOptions>>()
/** Task handles are local and excluded from command observers, content history and saved JSON. */
export function bindSheetTableConvertOptions<T extends object>(params: T, options: SheetTableConvertOptions): T {
  contexts.set(params, Object.freeze({ ...options })); return params
}
export function sheetTableConvertOptions(params: unknown): Readonly<SheetTableConvertOptions> | undefined {
  return params && typeof params === 'object' ? contexts.get(params) : undefined
}
const fields = ['unitId', 'tableId', 'sheetId', 'subUnitId', 'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host', 'maxMaterializationBytes', 'timeoutMs']
/** A provisional admission estimate includes prepared cells plus content-history copies, not measured heap. */
export const SHEET_TABLE_CONVERT_DEFAULT_MATERIALIZATION_BYTES = 256 * 1024 * 1024
const hostYield = () => new Promise<void>(resolve => globalThis.setTimeout(resolve, 0))

export function sheetTableConvertInput(raw: unknown): SheetTableConvertInput {
  assertSheetTableCommandContext(raw)
  if (Object.keys(raw).some(key => !fields.includes(key)) || typeof raw.unitId !== 'string' || !raw.unitId.trim()
    || !('tableId' in raw) || typeof raw.tableId !== 'string' || !raw.tableId.trim()) throw new TypeError('表格转换目标或参数无效。')
  for (const key of ['maxMaterializationBytes', 'timeoutMs'] as const) if (key in raw && raw[key] !== undefined
    && (typeof raw[key] !== 'number' || !Number.isSafeInteger(raw[key]) || raw[key] < 1 || raw[key] > 0xffff_ffff)) throw new RangeError('表格转换预算或超时无效。')
  return { ...raw, unitId: raw.unitId, tableId: raw.tableId } as SheetTableConvertInput
}

/** Source XML and raw DXF extensions cannot be discarded based only on a Canvas cache. */
export function assertSheetTableConvertibleStyle(table: SheetTableModel, workbook: WorkbookModel): void {
  const definition = table.styleDefinition ?? (table.nativeStyleSource ? undefined : sheetTableThemeByName(table.styleName, workbook))
  if (table.nativeStyleSource || table.styleName && !definition) throw new SheetTableConvertError('TABLE_CONVERT_STYLE_UNSUPPORTED',
    '此原生表格样式尚未完整投影，转换可能丢失格式；已保留原表格。')
  if (!definition) return
  const unsupported = new Set(['nativeDxf', 'nativeStyle', 'nativeStyleXml', 'nativeDxfXml', 'unsupported', 'sourceXml', 'patternFill', 'gradientFill'])
  const inspect = (value: unknown): void => {
    if (!value || typeof value !== 'object') return
    for (const [key, child] of Object.entries(value)) {
      if (unsupported.has(key) && child !== undefined && child !== null && child !== false) throw new SheetTableConvertError('TABLE_CONVERT_STYLE_UNSUPPORTED',
        '此表格样式含尚未投影的原生格式，转换前需要完整格式适配；已保留原表格。')
      inspect(child)
    }
  }
  inspect(definition)
}

/** Freeze physical table stripes/header/last row and direct/inherited formatting,
 * including sparse empty cells. Conditional formats remain separate live rules.
 * Preparation is cancellable and bounded; it is not a measured Worker/WASM path. */
export async function prepareSheetTableConvertStyles(workbook: WorkbookModel, raw: SheetTableConvertInput,
  options: SheetTableConvertOptions = {}): Promise<SheetTableConvertStylePlan> {
  const input = sheetTableConvertInput(raw), table = requireSheetTable(workbook, input.tableId, input.sheetId ?? input.subUnitId)
  if (input.unitId !== workbook.id) throw new RangeError('表格转换工作簿不一致。')
  assertSheetCommandRanges([table.range])
  const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)
  if (!sheet) throw new RangeError('表格转换工作表已关闭。')
  const start = performance.now(), signal = options.signal, progress = options.onProgress, owner = options.assertCurrent
  const identity: SheetTableConvertTaskIdentity = { requestId: `table-convert-${globalThis.crypto.randomUUID()}`, documentId: input.unitId,
    baseRevision: input.expectedRevision, kind: 'tableConvert' }
  const check = () => {
    if (signal?.aborted) throw new SheetTableConvertError('TABLE_CONVERT_CANCELLED', '已取消表格转换，原表格保持不变。')
    if (options.signal !== signal || options.onProgress !== progress || options.assertCurrent !== owner) throw new Error('表格转换任务上下文已改变。')
    if (performance.now() - start > (input.timeoutMs ?? 30_000)) throw new SheetTableConvertError('TABLE_CONVERT_TIMEOUT', '表格转换超时，原表格保持不变。')
    owner?.()
  }
  const report = (processed: number) => { check(); try { progress?.({ ...identity, phase: 'formatting', processed, total: cellCount }) } catch { /* Progress does not own content. */ } check() }
  check(); assertSheetTableConvertibleStyle(table, workbook)
  const cellCount = (table.range.endRow - table.range.startRow + 1) * (table.range.endCol - table.range.startCol + 1)
  const limit = input.maxMaterializationBytes ?? SHEET_TABLE_CONVERT_DEFAULT_MATERIALIZATION_BYTES
  // Existing cell payloads stay in the source model. Account for a conservative
  // cell allocation floor before cloning or enumerating a large rectangle.
  let estimatedMaterializationBytes = 8 * 1024 * 1024 + cellCount * 1_024 * 4
  if (!Number.isSafeInteger(cellCount) || cellCount < 1 || estimatedMaterializationBytes > limit) throw new SheetTableConvertError('TABLE_CONVERT_MEMORY_LIMIT',
    '表格转换的单元格、格式和撤销历史预计内存超过本次任务预算，原表格保持不变。')
  let snapshot = JSON.stringify(workbook)
  estimatedMaterializationBytes += snapshot.length * 2 * 4
  if (estimatedMaterializationBytes > limit) throw new SheetTableConvertError('TABLE_CONVERT_MEMORY_LIMIT', '表格转换的工作簿候选和撤销历史预计内存超过预算，原表格保持不变。')
  check()
  const candidate = JSON.parse(snapshot) as WorkbookModel, target = candidate.sheets.find(sheet => sheet.id === table.sheetId)!
  snapshot = ''
  let processed = 0, createdCells = 0, sliceStarted = performance.now()
  report(0)
  for (let row = table.range.startRow; row <= table.range.endRow; row++) for (let column = table.range.startCol; column <= table.range.endCol; column++) {
    const key = `${row}:${column}`, previous = sheet.cells[key], cell = target.cells[key] ?? createCell(row, column, null)
    const style = resolveSheetCellStyle(sheet, row, column, previous, workbook)
    // A full authored patch includes explicit missing edges/fill so lower-level
    // defaults or ordinary range themes cannot reappear after the table is gone.
    const authored: SheetCellStylePatch = explicitSheetCellStyle(style)
    cell.style = cloneModel(style); cell.authoredStyle = { ...cell.authoredStyle, ...authored,
      font: { ...cell.authoredStyle?.font, ...authored.font } }; cell.styleMaterialized = true
    // Retain cell/row/catalog source references and their unprojected fields.
    // The complete authored patch freezes modeled appearance above them;
    // conversion does not erase independently owned native/named cell sources.
    target.cells[key] = cell
    if (!previous) createdCells++
    estimatedMaterializationBytes += Math.max(0, JSON.stringify(cell).length * 2 + 256 - 1_024) * 4
    if (estimatedMaterializationBytes > limit) throw new SheetTableConvertError('TABLE_CONVERT_MEMORY_LIMIT', '表格转换的格式和撤销历史预计内存超过预算，原表格保持不变。')
    processed++
    if (processed % 256 === 0 || performance.now() - sliceStarted >= 8) { report(processed); await hostYield(); check(); sliceStarted = performance.now() }
  }
  report(processed); check()
  return { workbook: candidate, sheetId: table.sheetId, range: { ...table.range }, metrics: { ...identity, cellCount, createdCells, estimatedMaterializationBytes } }
}
