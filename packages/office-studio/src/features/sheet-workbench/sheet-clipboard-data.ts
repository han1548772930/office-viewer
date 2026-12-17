import { SheetCopyTypes, type SheetCopyType } from '../../domain/sheet-clipboard-modes.ts'
import { createCell, type CellRange, type SpreadsheetCell, type SpreadsheetSheet, type WorkbookModel } from '../../domain/model.ts'
import { sheetColumnWidth } from '../../domain/sheet-axis.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeSheetCellNotes } from '../../domain/sheet-cell-notes.ts'
import { assertWorkbookCellThreadBudget, normalizeSheetCellThreads } from '../../domain/sheet-cell-threads.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { assertSheetCommandRanges, assertSheetRangesEditable, iterateSheetCommandRangeIndex, sheetCommandRangeIndexIntersections, sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import { assertSheetClipboardWorkbookResources, captureSheetClipboardWorkbookResources } from './sheet-clipboard-workbook-resources.ts'
import { assertSheetClipboardObjectData, captureSheetClipboardObjectData } from './sheet-clipboard-object-data.ts'
import { assertClipboardObjectFormulas, captureClipboardObjectFormulas } from './sheet-clipboard-object-formulas.ts'
import { assertSheetClipboardSlicerTables, captureSheetClipboardSlicerTables } from './sheet-clipboard-slicer-tables.ts'
import { assertClipboardPivotDependencies } from './sheet-clipboard-cross-pivots.ts'
import type { SheetClipboardLocation, SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import { assertSheetClipboardExternalFormulas, captureSheetClipboardExternalFormulas } from './sheet-clipboard-external-links.ts'
import { resolveSheetCellStyle } from './sheet-style-inheritance.ts'
import { assertSheetStyleRegion, captureSheetStyleRegion, sheetStyleRegionCellStyle } from './sheet-style-region.ts'
import { assertSheetClipboardImages, captureSheetClipboardImages } from '../sheet-images/sheet-image-clipboard.ts'
import { normalizeSheetCellImage } from '../sheet-images/sheet-image-model.ts'
import { assertSheetClipboardTableFormulaScope, captureSheetClipboardTableFormulaScope } from './sheet-clipboard-table-bindings.ts'
import { nativeFormulaHidden, nativeFormulaValueOnly } from '../sheet-protection/sheet-native-capabilities.ts'
import { formulaAuthorCell, readFormulaSpillOwner } from '../formula/formula-spill.ts'
import { protectedFormulaArrayRange } from '../formula/formula-fixed-array.ts'
import { captureNativeCellMetadataCatalog, normalizeNativeCellMetadataBinding, normalizeNativeCellMetadataCatalog } from '../formula/native-cell-metadata.ts'
import { assertNativeCellMetadataCopyAccess, sheetClipboardNativeMetadataCells } from './sheet-cell-metadata-clipboard.ts'
import { assertFormulaSpillContentEdit } from './sheet-formula-spill-protection.ts'
import { isDefaultSheetCellStyle } from './sheet-style-region.ts'
import { assertSheetClipboardEmbeddings, captureSheetClipboardEmbeddings } from './sheet-embedding-clipboard.ts'
import { assertSheetRangeWork, drainSheetRangePlan, hasSheetRangeWorkerExecution, sheetRangeLimit } from './sheet-range-execution.ts'

// These are synchronous safety budgets, not measured performance thresholds. Larger transfers need the Worker path.
export const SHEET_CLIPBOARD_SYNC_CELL_BUDGET = 1_000_000
export const SHEET_CLIPBOARD_SERIALIZED_BYTE_BUDGET = 64 * 1024 * 1024

export function assertSheetClipboardArea(rows: number, columns: number): void {
  if (!Number.isSafeInteger(rows) || rows < 1 || rows > 1_048_576 || !Number.isSafeInteger(columns) || columns < 1 || columns > 16_384
    || rows * columns > sheetRangeLimit(SHEET_CLIPBOARD_SYNC_CELL_BUDGET)) {
    throw new RangeError('剪贴板范围超出当前同步处理预算。')
  }
}
export function assertSheetClipboardBytes(text: string): void {
  assertSheetRangeWork(text.length, SHEET_CLIPBOARD_SERIALIZED_BYTE_BUDGET, '剪贴板数据超出当前内存预算。', 'bytes')
  assertSheetRangeWork(new TextEncoder().encode(text).byteLength, SHEET_CLIPBOARD_SERIALIZED_BYTE_BUDGET, '剪贴板数据超出当前内存预算。', 'bytes')
}

export function expandSheetClipboardRange(sheet: Pick<SpreadsheetSheet, 'mergedRanges'>, range: CellRange): CellRange {
  assertSheetCommandRanges([range])
  let expanded = { ...range }, changed = true
  while (changed) {
    changed = false
    for (const merge of sheet.mergedRanges) {
      if (!sheetRangesIntersect(merge, expanded)) continue
      const next = { startRow: Math.min(expanded.startRow, merge.startRow), endRow: Math.max(expanded.endRow, merge.endRow),
        startCol: Math.min(expanded.startCol, merge.startCol), endCol: Math.max(expanded.endCol, merge.endCol) }
      if (JSON.stringify(next) !== JSON.stringify(expanded)) { expanded = next; changed = true }
    }
  }
  assertSheetCommandRanges([expanded])
  return expanded
}

/** Formula cache refreshes do not make a pending cut stale; original content, runs, styles and anchored resources do. */
export function sheetClipboardSourceFingerprint(sheet: SpreadsheetSheet, range: CellRange, workbook?: WorkbookModel): string {
  const cells = Object.values(sheet.cells).filter(cell => sheetRangeContainsCell(range, cell.row, cell.col))
    .sort((first, second) => first.row - second.row || first.col - second.col)
    .flatMap(input => {
      const cell = formulaAuthorCell(input)
      const { display: _display, value, cachedDataType, dataType, style, ...source } = cell
      const metadata = source.metadata ? { ...source.metadata } : undefined
      if (metadata) {
        for (const key of ['formulaError', 'formulaSpill', 'formulaSpillBlocked', 'formulaSpillOwner', 'formulaPresentation',
          'formulaHyperlink', 'formulaImage']) delete metadata[key]
        if (cell.formula) delete metadata.chartDependencyDateSource
      }
      delete source.metadata
      // Materialized spill blanks have no author cell. Direct formatting and
      // annotations still participate, including legacy fully specified styles.
      const hasStyle = cell.authoredStyle ? Object.keys(cell.authoredStyle).length > 0 : !isDefaultSheetCellStyle(style)
      if (!cell.formula && (value === null || value === '') && !cell.richText?.length && !cell.image && !cell.hyperlink && !cell.sparkline
        && !hasStyle && !cell.authoredStyleReference && !cell.clearedStyleProperties?.length && !cell.themeStyle && !Object.keys(metadata ?? {}).length) return []
      return [{ ...source, ...(cell.authoredStyle === undefined ? { style } : {}),
        ...(cell.formula ? {} : { value, dataType, cachedDataType }), ...(Object.keys(metadata ?? {}).length ? { metadata } : {}) }]
    })
  const resourceCapture = workbook ? captureSheetClipboardWorkbookResources(workbook, { unitId: workbook.id!, sheetId: sheet.id, range },
    Array.from({ length: range.endRow - range.startRow + 1 }, (_, offset) => range.startRow + offset)) : undefined
  const fingerprint = JSON.stringify({ cells, styleRegion: captureSheetStyleRegion(sheet, { start: range.startRow, end: range.endRow },
    { start: range.startCol, end: range.endCol }, workbook), merges: sheet.mergedRanges.filter(merge => sheetRangesIntersect(merge, range)),
    conditionalFormats: (sheet.conditionalFormats ?? []).filter(rule => rule.ranges.some(item => sheetRangesIntersect(item, range))),
    dataValidations: (sheet.dataValidations ?? []).filter(rule => rule.ranges.some(item => sheetRangesIntersect(item, range))),
    cellNotes: (sheet.cellNotes ?? []).filter(note => sheetRangeContainsCell(range, note.row, note.col)),
    cellThreads: (sheet.cellThreads ?? []).filter(thread => sheetRangeContainsCell(range, thread.row, thread.col)),
    rangeThemeRules: (sheet.rangeThemeRules ?? []).filter(rule => sheetRangesIntersect(rule.range, range)),
    ...(workbook ? { nativeCellMetadata: captureNativeCellMetadataCatalog(workbook, sheetClipboardNativeMetadataCells({
      cells: Object.fromEntries(Object.entries(sheet.cells).filter(([, cell]) => sheetRangeContainsCell(range, cell.row, cell.col))),
      workbookResources: resourceCapture?.resources,
    })) } : {}),
    ...(resourceCapture ? { workbookResources: resourceCapture.resources, sourceOrigin: resourceCapture.origin,
      embeddings: captureSheetClipboardEmbeddings(workbook!, sheet, range, Array.from({ length: range.endRow - range.startRow + 1 }, (_, offset) => range.startRow + offset)),
      images: captureSheetClipboardImages(workbook!, sheet, range, Array.from({ length: range.endRow - range.startRow + 1 }, (_, offset) => range.startRow + offset)) } : {}) })
  assertSheetClipboardBytes(fingerprint)
  return fingerprint
}

export interface CaptureSheetClipboardOptions {
  id?: string
  copyType?: SheetCopyType
  formulaOnly?: boolean
  revision?: number
  historyGeneration?: number
  userId?: string
}
export function captureSheetClipboard(workbook: WorkbookModel, location: SheetClipboardLocation, options: CaptureSheetClipboardOptions = {}): SheetClipboardSnapshot {
  return drainSheetRangePlan(iterateCaptureSheetClipboard(workbook, location, options))
}

export function* iterateCaptureSheetClipboard(workbook: WorkbookModel, location: SheetClipboardLocation,
  options: CaptureSheetClipboardOptions = {}): Generator<number, SheetClipboardSnapshot> {
  if (workbook.id !== location.unitId) throw new Error('复制目标不属于当前工作簿。')
  const sheet = workbook.sheets.find(item => item.id === location.sheetId)
  if (!sheet) throw new Error('复制的工作表已移除。')
  const range = expandSheetClipboardRange(sheet, location.range), userId = options.userId ?? 'local-user'
  if (!canViewWorksheetProtection(sheet, userId) || !canViewProtectedRanges(sheet, [range], userId)) throw new Error('当前用户没有复制此区域的权限。')
  if (options.copyType === SheetCopyTypes.Cut) {
    assertSheetRangesEditable(sheet, [range], userId)
    assertFormulaSpillContentEdit(sheet, [range])
  }
  assertSheetClipboardArea(range.endRow - range.startRow + 1, range.endCol - range.startCol + 1)
  const filtered = new Set([...(sheet.autoFilter?.filteredRows ?? []), ...(workbook.tables ?? [])
    .filter(table => table.sheetId === sheet.id).flatMap(table => table.autoFilter?.filteredRows ?? [])])
  const copiedMerges = sheet.mergedRanges.filter(merge => sheetRangesIntersect(merge, range))
  const rows: number[] = []
  for (let row = range.startRow; row <= range.endRow; row++) {
    // A move preserves the physical rectangle. A merge crossing a filtered row must retain its complete geometry.
    if (options.copyType !== SheetCopyTypes.Cut && filtered.has(row) && !copiedMerges.some(merge => row >= merge.startRow && row <= merge.endRow)) continue
    rows.push(row)
  }
  if (!rows.length) throw new RangeError('所选区域没有可复制的可见行。')
  const columns = Array.from({ length: range.endCol - range.startCol + 1 }, (_, offset) => range.startCol + offset)
  const rowOffsets = new Map(rows.map((row, offset) => [row, offset])), cells: Record<string, SpreadsheetCell> = Object.create(null)
  const hiddenCells: SpreadsheetCell[] = []
  for (const cell of Object.values(sheet.cells)) {
    if (!sheetRangeContainsCell(range, cell.row, cell.col)) continue
    const spill = readFormulaSpillOwner(cell)
    const protectedCell = nativeFormulaHidden(workbook, sheet, cell.row, cell.col)
    const protectedSpill = !!spill && nativeFormulaHidden(workbook, sheet, spill.row, spill.column)
    const hidden = protectedCell || protectedSpill
    const raw = cell.metadata?.source as { formula?: unknown; nativeFormula?: unknown } | undefined
    if (protectedSpill || protectedCell && (cell.formula || cell.metadata?.unresolvedNativeFormula || cell.metadata?.nativeFormula || raw?.formula || raw?.nativeFormula)) {
      if (options.copyType === SheetCopyTypes.Cut) throw new Error('不能剪切包含受保护隐藏公式的区域。')
      hiddenCells.push(cell)
    }
    const row = rowOffsets.get(cell.row), col = cell.col - range.startCol
    const fixed = protectedFormulaArrayRange(cell, cell.row, cell.col)
    const partial = !!fixed && (fixed.endCol > range.endCol || row === undefined
      || rowOffsets.get(fixed.endRow) !== row + fixed.endRow - fixed.startRow)
    if (row === undefined || options.formulaOnly && (!cell.formula || hidden || partial)) continue
    const id = `${row}:${col}`, copy = cloneModel(hidden || partial ? nativeFormulaValueOnly(cell) : cell)
    cells[id] = { ...copy, style: resolveSheetCellStyle(sheet, cell.row, cell.col, cell, workbook), id, row, col }
  }
  const resources = options.formulaOnly ? undefined : captureSheetClipboardWorkbookResources(workbook, { ...location, range }, rows,
    options.copyType === SheetCopyTypes.Cut ? undefined : userId)
  for (const table of resources?.resources.tables ?? []) {
    const affected = new Set(hiddenCells.filter(cell => sheetRangeContainsCell(table.range, cell.row, cell.col)).map(cell => cell.col))
    const savedTotals = table.totalsRowSource?.columns ?? {}
    let redactNativeSource = false
    for (const [offset, column] of table.columns.entries()) {
      const col = table.range.startCol + offset, saved = savedTotals[column.id]
      if (!affected.has(col) && !(saved?.cell.formula && nativeFormulaHidden(workbook, sheet, saved.cell.row, saved.cell.col))) continue
      if (options.copyType === SheetCopyTypes.Cut) throw new Error('不能剪切隐藏公式的表格列。')
      // A calculated column and its retained native XML may duplicate the cell formula.
      column.formula = null; column.totalsRowFormula = null
      delete column.formulaIsArray; delete column.totalsRowFormulaIsArray; delete column.totalsRowFunction; delete column.publicSource
      delete savedTotals[column.id]; redactNativeSource = true
    }
    if (redactNativeSource) delete table.officeSource
  }
  const cellNotes = options.formulaOnly ? [] : (sheet.cellNotes ?? []).filter(note => rowOffsets.has(note.row)
    && note.col >= range.startCol && note.col <= range.endCol)
  const cellThreads = options.formulaOnly ? [] : (sheet.cellThreads ?? []).filter(thread => rowOffsets.has(thread.row)
    && thread.col >= range.startCol && thread.col <= range.endCol)
  const snapshot: SheetClipboardSnapshot = {
    version: 1, id: options.id ?? crypto.randomUUID(), copyType: options.copyType ?? SheetCopyTypes.Copy, formulaOnly: options.formulaOnly ?? false,
    rows, columns, cells,
    styleRegion: options.formulaOnly ? undefined : captureSheetStyleRegion(sheet, rows, columns, workbook),
    merges: options.formulaOnly ? [] : copiedMerges.map(merge => ({ startRow: rowOffsets.get(merge.startRow)!, endRow: rowOffsets.get(merge.endRow)!,
      startCol: merge.startCol - range.startCol, endCol: merge.endCol - range.startCol })),
    columnWidths: columns.map(column => sheetColumnWidth(sheet, column)),
    conditionalFormats: options.formulaOnly ? undefined : cloneModel((sheet.conditionalFormats ?? []).filter(rule => rule.ranges.some(item => sheetRangesIntersect(item, range)))),
    dataValidations: options.formulaOnly ? undefined : cloneModel((sheet.dataValidations ?? []).filter(rule => rule.ranges.some(item => sheetRangesIntersect(item, range)))),
    ...(cellNotes.length ? { cellNotes: cloneModel(cellNotes) } : {}),
    ...(cellThreads.length ? { cellThreads: cloneModel(cellThreads) } : {}),
    ...(resources ? { workbookResources: resources.resources, sourceOrigin: resources.origin, sourceBounds: resources.bounds } : {}),
    ...(resources?.pivotDependencies ? { pivotDependencies: resources.pivotDependencies } : {}),
    ...(resources ? { images: captureSheetClipboardImages(workbook, sheet, range, rows) } : {}),
    ...(resources ? { embeddings: captureSheetClipboardEmbeddings(workbook, sheet, range, rows) } : {}),
    source: { ...location, range, sheetName: sheet.name, date1904: workbook.date1904, revision: options.revision, historyGeneration: options.historyGeneration,
      tableFormulaScope: captureSheetClipboardTableFormulaScope(workbook, resources?.resources.tables ?? []),
      fingerprint: options.copyType === SheetCopyTypes.Cut ? sheetClipboardSourceFingerprint(sheet, range, workbook) : 'copy' },
  }
  const nativeCellMetadata = captureNativeCellMetadataCatalog(workbook, sheetClipboardNativeMetadataCells(snapshot))
  if (!hasSheetRangeWorkerExecution()) assertNativeCellMetadataCopyAccess(workbook, nativeCellMetadata, userId)
  if (nativeCellMetadata) snapshot.nativeCellMetadata = nativeCellMetadata
  const externalFormulaLinks = captureSheetClipboardExternalFormulas(workbook, snapshot)
  if (externalFormulaLinks) snapshot.externalFormulaLinks = externalFormulaLinks
  if (snapshot.copyType === SheetCopyTypes.Copy && snapshot.workbookResources) {
    const slicerTables = captureSheetClipboardSlicerTables(workbook, snapshot)
    if (slicerTables) snapshot.slicerTables = slicerTables
    const data = yield* captureSheetClipboardObjectData(workbook, snapshot, userId)
    if (data.length) {
      snapshot.objectData = data
      const formulas = yield* captureClipboardObjectFormulas(workbook, snapshot, userId)
      if (formulas) {
        snapshot.objectFormulas = formulas
        try { assertSheetClipboardBytes(JSON.stringify(snapshot)) }
        catch (error) {
          if (!(error instanceof RangeError)) throw error
          delete snapshot.objectFormulas
        }
      }
    }
  }
  assertSheetClipboardSnapshot(snapshot)
  return snapshot
}

/** Formatting-only blank cells are projected without changing the sparse snapshot. */
export function sheetClipboardCellAt(snapshot: SheetClipboardSnapshot, row: number, col: number): SpreadsheetCell | undefined {
  const stored = snapshot.cells[`${row}:${col}`]
  if (stored || !snapshot.styleRegion) return stored
  const cell = createCell(row, col, null)
  cell.style = sheetStyleRegionCellStyle(snapshot.styleRegion, row, col)
  cell.authoredStyle = cloneModel(cell.style)
  return cell
}

/** API data is checked before its sparse coordinates, styles or formulas can reach a model mutation. */
export function assertSheetClipboardSnapshot(value: SheetClipboardSnapshot): void {
  if (!value || value.version !== 1 || typeof value.id !== 'string' || !value.id.trim()
    || !['copy', 'cut'].includes(value.copyType) || typeof value.formulaOnly !== 'boolean'
    || !Array.isArray(value.rows) || !Array.isArray(value.columns) || !Array.isArray(value.columnWidths)
    || !value.cells || typeof value.cells !== 'object' || Array.isArray(value.cells) || !Array.isArray(value.merges)) {
    throw new TypeError('剪贴板快照无效。')
  }
  assertSheetClipboardArea(value.rows.length, value.columns.length)
  if (value.styleRegion !== undefined) {
    if (value.formulaOnly || value.externalFormat) throw new TypeError('继承样式采样只适用于内部普通剪贴板。')
    assertSheetStyleRegion(value.styleRegion, value.rows.length, value.columns.length)
  }
  for (const [indices, limit] of [[value.rows, 1_048_576], [value.columns, 16_384]] as const) {
    if (indices.some((index, offset) => !Number.isSafeInteger(index) || index < 0 || index >= limit || offset > 0 && index <= indices[offset - 1]!)) {
      throw new RangeError('剪贴板源坐标无效。')
    }
  }
  if (value.columnWidths.length !== value.columns.length || value.columnWidths.some(width => !Number.isFinite(width) || width < 0 || width > 2000)) {
    throw new RangeError('剪贴板列宽无效。')
  }
  if (value.cellNotes !== undefined || value.cellThreads !== undefined) {
    const cellNotes = value.cellNotes === undefined ? [] : normalizeSheetCellNotes(value.cellNotes)
    const cellThreads = value.cellThreads === undefined ? [] : normalizeSheetCellThreads(value.cellThreads)
    const rows = new Set(value.rows), columns = new Set(value.columns)
    if (value.formulaOnly || value.externalFormat || [...cellNotes, ...cellThreads].some(item => !rows.has(item.row) || !columns.has(item.col))) {
      throw new TypeError('剪贴板评论或批注不属于来源单元格。')
    }
    assertWorkbookCellThreadBudget([{ cellNotes, cellThreads }])
  }
  for (const [key, cell] of Object.entries(value.cells)) {
    if (!cell || !Number.isSafeInteger(cell.row) || !Number.isSafeInteger(cell.col) || cell.row < 0 || cell.col < 0
      || cell.row >= value.rows.length || cell.col >= value.columns.length || key !== `${cell.row}:${cell.col}`
      || cell.id !== key || cell.formula !== null && typeof cell.formula !== 'string' || typeof cell.display !== 'string'
      || !cell.style || !cell.style.font || !Number.isFinite(cell.style.font.size) || typeof cell.style.font.family !== 'string'
      || typeof cell.style.numberFormat !== 'string' || ![null, 'string', 'number', 'boolean'].includes(cell.value === null ? null : typeof cell.value)
      || typeof cell.value === 'number' && !Number.isFinite(cell.value)) throw new TypeError('剪贴板单元格无效。')
    if (cell.image) normalizeSheetCellImage(cell.image)
  }
  const nativeCellMetadata = normalizeNativeCellMetadataCatalog(value.nativeCellMetadata)
  if (value.nativeCellMetadataRetainedSources !== undefined && (!nativeCellMetadata
    || !Array.isArray(value.nativeCellMetadataRetainedSources) || value.nativeCellMetadataRetainedSources.length > nativeCellMetadata.sources.length
    || new Set(value.nativeCellMetadataRetainedSources).size !== value.nativeCellMetadataRetainedSources.length
    || value.nativeCellMetadataRetainedSources.some(id => !nativeCellMetadata.sources.some(source => source.id === id)))) {
    throw new TypeError('剪贴板原生元数据读取来源无效。')
  }
  if (nativeCellMetadata && value.externalFormat) throw new TypeError('外部文本/HTML 不能注入原生单元格元数据。')
  for (const cell of sheetClipboardNativeMetadataCells(value)) {
    const binding = normalizeNativeCellMetadataBinding(cell.metadata?.nativeCellMetadata)
    if (binding && !nativeCellMetadata?.sources.some(source => source.id === binding.sourceId)) throw new TypeError('剪贴板单元格缺少原生元数据来源。')
  }
  assertSheetCommandRanges(value.merges)
  if (value.merges.some(merge => merge.endRow >= value.rows.length || merge.endCol >= value.columns.length)) throw new RangeError('剪贴板合并范围无效。')
  // Portable HTML enters through the snapshot path, bypassing the table
  // occupancy grid. Validate cross-branch intersections before expanding it.
  if (value.merges.length > 1) {
    const overlap = '剪贴板合并区域重叠。'
    let available = value.rows.length * value.columns.length
    for (const merge of value.merges) {
      available -= (merge.endRow - merge.startRow + 1) * (merge.endCol - merge.startCol + 1)
      if (available < 0) throw new RangeError(overlap)
    }
    const index = drainSheetRangePlan(iterateSheetCommandRangeIndex(value.merges, overlap))
    for (const [owner, range] of value.merges.entries()) {
      for (const hit of sheetCommandRangeIndexIntersections(index, range)) if (hit !== owner) throw new RangeError(overlap)
    }
  }
  if (value.source) {
    if (![value.source.unitId, value.source.sheetId, value.source.sheetName, value.source.fingerprint].every(item => typeof item === 'string')
      || !value.source.unitId || !value.source.sheetId || value.source.date1904 !== undefined && typeof value.source.date1904 !== 'boolean') {
      throw new TypeError('剪贴板源标识或日期系统无效。')
    }
    assertSheetCommandRanges([value.source.range])
    if (value.rows.some(row => row < value.source!.range.startRow || row > value.source!.range.endRow)
      || value.columns.some(column => column < value.source!.range.startCol || column > value.source!.range.endCol)) throw new RangeError('剪贴板源范围无效。')
  }
  if (value.copyType === SheetCopyTypes.Cut && (!value.source || value.formulaOnly)) throw new TypeError('剪切快照缺少有效源区域。')
  assertSheetClipboardTableFormulaScope(value)
  for (const rules of [value.conditionalFormats, value.dataValidations]) if (rules !== undefined) {
    if (!Array.isArray(rules)) throw new TypeError('剪贴板范围资源无效。')
    for (const rule of rules) {
      if (!rule || typeof rule.id !== 'string' || !Array.isArray(rule.ranges)) throw new TypeError('剪贴板范围资源无效。')
      assertSheetCommandRanges(rule.ranges)
    }
  }
  if (value.workbookResources !== undefined) {
    if (!value.source || value.formulaOnly || value.externalFormat || Object.hasOwn(value.workbookResources, 'externalLinks')) throw new TypeError('工作簿对象需要内部剪贴板源。')
    assertSheetClipboardWorkbookResources(value.workbookResources, { source: value.source, rows: value.rows, columns: value.columns,
      sourceOrigin: value.sourceOrigin, sourceBounds: value.sourceBounds })
  }
  if (value.sourceOrigin !== undefined && (!value.sourceOrigin || ![value.sourceOrigin.left, value.sourceOrigin.top].every(Number.isFinite))) {
    throw new TypeError('剪贴板源位置无效。')
  }
  if (value.sourceBounds !== undefined && (!value.sourceBounds || ![value.sourceBounds.left, value.sourceBounds.top, value.sourceBounds.width, value.sourceBounds.height].every(Number.isFinite)
    || value.sourceBounds.left < 0 || value.sourceBounds.top < 0 || value.sourceBounds.width < 0 || value.sourceBounds.height < 0)) {
    throw new TypeError('剪贴板源范围几何无效。')
  }
  assertSheetClipboardExternalFormulas(value)
  assertSheetClipboardSlicerTables(value)
  assertClipboardPivotDependencies(value)
  assertSheetClipboardObjectData(value)
  assertClipboardObjectFormulas(value)
  assertSheetClipboardBytes(JSON.stringify(value))
  assertSheetClipboardImages(value)
  assertSheetClipboardEmbeddings(value)
}
