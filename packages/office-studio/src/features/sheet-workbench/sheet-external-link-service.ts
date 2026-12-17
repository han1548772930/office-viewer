import { isSheetListValidation } from '../../domain/sheet-validation-types.ts'
import type { SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { inferSheetCellValueType, normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { EXTERNAL_LINK_PATH_TYPE, normalizeWorkbookExternalLinks, workbookExternalLinkTarget,
  WORKBOOK_EXTERNAL_CACHE_CELLS, type WorkbookExternalCell, type WorkbookExternalLink, type WorkbookLinkUpdateMode } from '../../domain/sheet-external-links.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { canNativeWorkbookStructure } from '../sheet-protection/workbook-native-capabilities.ts'
import { mapExternalFormulaSlots } from '../formula/formula-external-slots.ts'
import { indexFormulaDefinedNames, readFormulaDefinedNames, rewriteWorkbookFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { bindFormulaReferences } from '../formula/formula-reference-binding.ts'
import { parseFormula } from '../formula/formula-parser.ts'
import { rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { readFormulaSpillOwner } from '../formula/formula-spill.ts'
import { mapConditionalFormatFormulas } from '../conditional-formatting/conditional-format-formulas.ts'
import { rewriteSheetShapeFormulaBindings } from './sheet-worksheet-references.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'

export type ExternalWorkbookLinkChange =
  | { kind: 'updateMode'; mode: WorkbookLinkUpdateMode }
  | { kind: 'attach'; sourceName: string; newTarget?: string }
  | { kind: 'refresh' | 'changeSource'; slot: number; sourceName: string; newTarget?: string }
  | { kind: 'break'; slots: number[] }
  | { kind: 'refreshResolved'; slots?: number[] }
  | { kind: 'refreshAll'; sources: ExternalWorkbookLinkSource[] }
export interface ExternalWorkbookLinkSource { slot: number; sourceName: string }
export interface WorkbookExternalLinkSummary { slot: number; target?: string; sheetCount: number; cacheSheets: number; kind: 'workbook' | 'opaque'; refreshError: boolean }

/** Ordered link metadata is safe to show without loading any stored URI. */
export function externalWorkbookLinkSummaries(workbook: Pick<WorkbookModel, 'externalLinks'>): WorkbookExternalLinkSummary[] {
  return (workbook.externalLinks?.links ?? []).map((link, index) => ({ slot: index + 1, target: workbookExternalLinkTarget(link),
    kind: link.opaqueXml === undefined ? 'workbook' : 'opaque', sheetCount: link.sheetNames.length, cacheSheets: link.sheets.length,
    refreshError: link.sheets.some(sheet => sheet.refreshError) }))
}

/** ONLYOFFICE web-apps f79972a, common/main/lib/controller/ExternalLinks.js::onNeedUpdateExternalReferenceOnOpen.
 * A persisted update preference never grants this browser access to arbitrary link addresses. */
export function workbookExternalLinkStartup(mode: WorkbookLinkUpdateMode, links: readonly WorkbookExternalLinkSummary[], hasResolver: boolean): 'skip' | 'prompt' | 'resolve' {
  if (mode === 'never' || !links.some(link => link.kind === 'workbook' && link.target)) return 'skip'
  return mode === 'always' && hasResolver ? 'resolve' : 'prompt'
}

export function resolvedExternalWorkbookSlots(links: readonly WorkbookExternalLink[], slots?: readonly number[]): Array<{ slot: number; target: string }> {
  const allowed = links.flatMap((link, index) => {
    const target = workbookExternalLinkTarget(link)
    return link.opaqueXml === undefined && target ? [{ slot: index + 1, target }] : []
  })
  const result = slots === undefined ? allowed : allowed.filter(item => slots.includes(item.slot))
  if (!result.length || slots && result.length !== slots.length) throw new Error('指定的工作簿链接不存在，或没有可以解析的文件路径。')
  return result
}

export function externalWorkbookCacheCell(cell: SpreadsheetCell): WorkbookExternalCell | undefined {
  if (cell.value === null || cell.value === undefined) return undefined
  const type = normalizeSheetCellValueType(cell.formula ? cell.cachedDataType : cell.dataType) ?? inferSheetCellValueType(cell.value)
  const kind = type === 'error' ? 'e' : typeof cell.value === 'number' ? 'n' : typeof cell.value === 'boolean' ? 'b' : 'str'
  return { row: cell.row, col: cell.col, kind, value: typeof cell.value === 'boolean' ? cell.value ? '1' : '0' : String(cell.value) }
}

/** Refresh consumes a user-supplied, parsed workbook, never a URI in a received file. */
export async function captureExternalWorkbookCache(source: WorkbookModel, userId: string, assertCurrent: () => void): Promise<WorkbookExternalLink> {
  const iterator = iterateExternalWorkbookCache(source, userId)
  while (true) {
    assertCurrent()
    const step = iterator.next()
    if (step.done) return step.value
    await new Promise<void>(resolve => setTimeout(resolve, 0))
  }
}

/** The same cache capture runs cooperatively in an existing Worker or on the
 * host. It filters denied cells before they can enter a foreign workbook. */
export function* iterateExternalWorkbookCache(source: WorkbookModel, userId: string): Generator<number, WorkbookExternalLink> {
  const readable = source.sheets.filter(sheet => !sheet.metadata?.officeChartSheet && canViewWorksheetProtection(sheet, userId))
  if (!readable.length) throw new Error('所选文件没有可读取的工作表。')
  const sourceIds = new Map(readable.map((sheet, index) => [sheet.id, index]))
  const book: WorkbookExternalLink = { relationships: [], sheetNames: readable.map(sheet => sheet.name), sheets: [], definedNames: [] }
  let visited = 0, stored = 0, textUnits = 0
  for (const [sheetId, sheet] of readable.entries()) {
    const cells: WorkbookExternalCell[] = []
    for (const key in sheet.cells) {
      if (++visited % 4096 === 0) yield visited
      const cell = sheet.cells[key]!
      if (cell.value === null || cell.value === undefined || !canViewProtectedRanges(sheet,
        [{ startRow: cell.row, endRow: cell.row, startCol: cell.col, endCol: cell.col }], userId)) continue
      const cached = externalWorkbookCacheCell(cell)
      if (cached) {
        textUnits += cached.value?.length ?? 0
        if (++stored > WORKBOOK_EXTERNAL_CACHE_CELLS || textUnits > 64 * 1024 * 1024) throw new RangeError('外部工作簿缓存超出容量。')
        cells.push(cached)
      }
    }
    book.sheets.push({ sheetId, cells })
  }
  book.definedNames = readFormulaDefinedNames(source).flatMap(name => name.expression !== undefined && (!name.owner || sourceIds.has(name.owner))
    ? [{ name: name.name, refersTo: name.expression, ...(name.owner ? { sheetId: sourceIds.get(name.owner)! } : {}) }] : [])
  for (const table of source.tables ?? []) {
    const sheetId = sourceIds.get(table.sheetId)
    if (sheetId === undefined || !canViewProtectedRanges(readable[sheetId]!, [table.range], userId)) continue
    const { startRow, endRow, startCol, endCol } = table.range
    if (endCol - startCol + 1 !== table.columns.length) throw new RangeError('外部表格列数与区域不匹配。')
    const columns: string[] = []
    for (const column of table.columns) {
      if (++visited % 4096 === 0) yield visited
      columns.push(column.name)
    }
    ;(book.tables ??= []).push({ name: table.name, sheetId, startRow, endRow, startCol,
      showHeaderRow: table.showHeaderRow, showTotalsRow: table.showTotalsRow, columns })
  }
  return normalizeWorkbookExternalLinks({ links: [book] }).links[0]!
}

/** Match explicitly selected files to the ordered link catalog without inspecting or opening a URI. */
export function matchExternalWorkbookLinkSources(links: readonly WorkbookExternalLinkSummary[], filenames: readonly string[]): ExternalWorkbookLinkSource[] {
  const normalize = (value: string) => value.normalize('NFC').toLowerCase()
  const sources = new Map<string, string>()
  for (const name of filenames) {
    const key = normalize(name)
    if (sources.has(key)) throw new Error('有重名的本地文件，请分别更新所选链接。')
    sources.set(key, name)
  }
  const output = links.filter(link => link.kind === 'workbook').map(link => {
    const basename = link.target?.split(/[?#]/u)[0]?.split(/[/\\]/u).at(-1) ?? ''
    let decoded = basename
    try { decoded = decodeURIComponent(basename) } catch { /* match the authored name */ }
    const name = sources.get(normalize(decoded))
    if (!name) throw new Error(`请为链接 [${link.slot}] 选择同名本地文件；要使用不同文件，请更改源。`)
    sources.delete(normalize(decoded))
    return { slot: link.slot, sourceName: name }
  })
  if (!output.length || sources.size) throw new Error('请选择与每个工作簿链接一一对应的本地文件。')
  return output
}

export function validateExternalRefreshSources(links: readonly WorkbookExternalLink[], sources: readonly ExternalWorkbookLinkSource[]): void {
  const slots = new Set(sources.map(source => source.slot))
  const workbookSlots = links.flatMap((link, index) => link.opaqueXml === undefined ? [index + 1] : [])
  if (!workbookSlots.length || slots.size !== sources.length || slots.size !== workbookSlots.length || workbookSlots.some(slot => !slots.has(slot))) {
    throw new Error('刷新全部必须覆盖当前所有可更新的工作簿链接。')
  }
}

function targetPath(change: Extract<ExternalWorkbookLinkChange, { sourceName: string }>): string {
  const value = change.newTarget ?? encodeURIComponent(change.sourceName)
  if (typeof value !== 'string' || !value.trim() || /[\u0000-\u0020]/u.test(value) || value.length > 8192) throw new TypeError('外部工作簿路径无效。')
  return value
}

const freezeCell = (cell: SpreadsheetCell): void => {
  const typed = normalizeSheetCellValueType(cell.cachedDataType) ?? (cell.formula ? undefined : normalizeSheetCellValueType(cell.dataType))
  cell.formula = null
  cell.dataType = typed && typed !== 'formula' ? typed : inferSheetCellValueType(cell.value)
  delete cell.cachedDataType
  if (cell.metadata) {
    for (const field of ['source', 'formulaError', 'formulaSpill', 'formulaSpillBlocked', 'formulaSpillOwner', 'formulaHyperlink', 'formulaImage', 'formulaPresentation',
      'nativeFormula', 'unresolvedNativeFormula', 'tableCalculatedColumn', 'chartDependencyDateSource', 'chartDependencyFormulaSource']) delete cell.metadata[field]
    if (!Object.keys(cell.metadata).length) delete cell.metadata
  }
}

function disconnect(workbook: WorkbookModel, slots: number[], userId: string): void {
  const catalog = workbook.externalLinks?.links ?? [], removed = new Set(slots)
  if (!Array.isArray(slots) || !slots.length || slots.some(slot => !Number.isSafeInteger(slot) || slot < 1 || slot > catalog.length || catalog[slot - 1]!.opaqueXml !== undefined)) {
    throw new RangeError('请选择要断开的有效工作簿链接。')
  }
  const remap = new Map<number, number>()
  let next = 0
  for (let slot = 1; slot <= catalog.length; slot++) if (!removed.has(slot)) remap.set(slot, ++next)
  const rewrite = (formula: string) => {
    let freezes = false
    const expression = mapExternalFormulaSlots(formula, slot => {
      if (removed.has(slot)) { freezes = true; return null }
      return remap.get(slot)
    })
    return { expression, freezes }
  }
  const rewriteExpression = (formula: string) => rewrite(formula).expression
  const named = indexFormulaDefinedNames(workbook)
  const hasAffectedName = [...named.values()].some(name => name.expression !== undefined && rewrite(name.expression).freezes)
  const observed = new Map<string, boolean>()
  function referencesRemovedName(formula: string, sheet: SpreadsheetSheet, cell?: { row: number; col: number }): boolean {
    if (!hasAffectedName) return false
    const key = `${sheet.id}\0${cell?.row ?? ''}:${cell?.col ?? ''}\0${formula}`, previous = observed.get(key)
    if (previous !== undefined) return previous
    let found = false
    try {
      bindFormulaReferences(parseFormula(formula), workbook, sheet, named, cell && { row: cell.row, column: cell.col },
        slot => { if (removed.has(slot)) found = true })
    } catch { /* Unsupported formula syntax retains its existing static rewrite. */ }
    if (observed.size < 8192) observed.set(key, found)
    return found
  }
  for (const sheet of workbook.sheets) {
    const frozen = new Set<string>()
    const authorizeCell = (cell: SpreadsheetCell) => {
      if (!canViewWorksheetProtection(sheet, userId) || !canViewProtectedRanges(sheet,
        [{ startRow: cell.row, endRow: cell.row, startCol: cell.col, endCol: cell.col }], userId)) throw new Error('外部链接包含不可访问的单元格。')
    }
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.formula) continue
      const { expression, freezes: direct } = rewrite(cell.formula)
      const freezes = direct || referencesRemovedName(cell.formula, sheet, cell)
      if (expression === cell.formula && !freezes) continue
      authorizeCell(cell)
      if (!freezes) { rewriteFormulaImportCell(cell, expression); continue }
      if (cell.value === null && !cell.cachedDataType) throw new Error('有引用未取得结果；请先更新链接并重新计算，再断开。')
      freezeCell(cell); frozen.add(`${cell.row}:${cell.col}`)
    }
    if (frozen.size) for (const cell of Object.values(sheet.cells)) {
      const owner = readFormulaSpillOwner(cell)
      if (owner && owner.sheetId === sheet.id && frozen.has(`${owner.row}:${owner.column}`)) { authorizeCell(cell); freezeCell(cell) }
    }
    for (const rule of sheet.dataValidations ?? []) {
      if (rule.formula1 && (!isSheetListValidation(rule.type) || rule.formula1.startsWith('='))) rule.formula1 = rewriteExpression(rule.formula1)
      if (rule.formula2) rule.formula2 = rewriteExpression(rule.formula2)
    }
    if (sheet.conditionalFormats) sheet.conditionalFormats = sheet.conditionalFormats.map(rule => mapConditionalFormatFormulas(rule, rewriteExpression))
    for (const shape of sheet.shapes ?? []) rewriteSheetShapeFormulaBindings(shape.shapeData, rewriteExpression)
  }
  rewriteWorkbookFormulaDefinedNames(workbook, rewriteExpression)
  for (const table of workbook.tables ?? []) for (const column of table.columns) {
    for (const key of ['formula', 'totalsRowFormula'] as const) {
      const formula = column[key]
      if (!formula) continue
      const { expression, freezes: direct } = rewrite(formula)
      const sheet = workbook.sheets.find(item => item.id === table.sheetId)
      const freezes = direct || !!sheet && referencesRemovedName(formula, sheet)
      column[key] = freezes ? null : expression
      if (freezes) {
        delete table.officeSource
        if (key === 'formula') delete column.formulaIsArray
        else { delete column.totalsRowFormulaIsArray; delete column.totalsRowFunction }
      }
    }
    const saved = table.totalsRowSource?.columns[column.id]
    if (saved?.cell.formula) {
      const { expression, freezes: direct } = rewrite(saved.cell.formula)
      const sheet = workbook.sheets.find(item => item.id === table.sheetId)
      if (direct || !!sheet && referencesRemovedName(saved.cell.formula, sheet, saved.cell)) { freezeCell(saved.cell); saved.columnFormula = null; delete saved.formulaIsArray }
      else if (expression !== saved.cell.formula) { rewriteFormulaImportCell(saved.cell, expression); saved.columnFormula = column.totalsRowFormula }
    }
  }
  workbook.externalLinks = { ...workbook.externalLinks, links: catalog.filter((_, index) => !removed.has(index + 1)) }
}

function refreshedLink(cache: WorkbookExternalLink, previous: WorkbookExternalLink, target: string, replace: boolean): WorkbookExternalLink {
  let relationshipId = previous.relationshipId ?? 'rIdExternalBook'
  if (!previous.relationshipId) while (previous.relationships.some(relation => relation.id === relationshipId)) relationshipId += '_'
  const relationships = replace ? [] : previous.relationships.filter(relation => relation.id !== relationshipId)
  return { ...cache, relationshipId, relationships: [...relationships, { id: relationshipId, kind: EXTERNAL_LINK_PATH_TYPE, target }] }
}

/** Compare prepared receipts without normalizing/copying an entire unchanged
 * million-cell catalog. Validation and publication remain in the command. */
export function externalWorkbookRefreshUnchanged(workbook: WorkbookModel, change: ExternalWorkbookLinkChange,
  cache?: WorkbookExternalLink, batchCache?: ReadonlyMap<number, WorkbookExternalLink>): boolean {
  const links = workbook.externalLinks?.links ?? []
  const unchanged = (slot: number, receipt: WorkbookExternalLink | undefined, sourceName?: string) => {
    const previous = links[slot - 1]
    if (!receipt || !previous || previous.opaqueXml !== undefined) return false
    const target = workbookExternalLinkTarget(previous) ?? (sourceName ? targetPath({ kind: 'refresh', slot, sourceName }) : undefined)
    return target !== undefined && equivalentModelData(previous, refreshedLink(receipt, previous, target, false))
  }
  if (change.kind === 'refresh') return unchanged(change.slot, cache, change.sourceName)
  if (change.kind === 'refreshResolved') {
    const sources = resolvedExternalWorkbookSlots(links, change.slots)
    return !!batchCache && batchCache.size === sources.length && sources.every(source => unchanged(source.slot, batchCache.get(source.slot)))
  }
  if (change.kind === 'refreshAll') {
    validateExternalRefreshSources(links, change.sources)
    return !!batchCache && batchCache.size === change.sources.length && change.sources.every(source => unchanged(source.slot, batchCache.get(source.slot), source.sourceName))
  }
  return false
}

/** Apply to a detached workbook candidate; command publication owns history and permissions. */
export function applyExternalWorkbookLinkChange(workbook: WorkbookModel, change: ExternalWorkbookLinkChange, userId: string,
  cache?: WorkbookExternalLink, batchCache?: ReadonlyMap<number, WorkbookExternalLink>): void {
  if (!canNativeWorkbookStructure(workbook)) throw new Error('工作簿结构已保护，不能修改外部链接。')
  if (change.kind === 'break') { disconnect(workbook, change.slots, userId); return }
  const current = workbook.externalLinks ?? { links: [] }
  if (change.kind === 'updateMode') { workbook.externalLinks = normalizeWorkbookExternalLinks({ ...current, updateMode: change.mode }); return }
  const links = [...current.links]
  if (change.kind === 'refreshResolved') {
    const sources = resolvedExternalWorkbookSlots(links, change.slots)
    if (!batchCache || batchCache.size !== sources.length) throw new Error('链接源缓存未全部准备完成。')
    for (const { slot, target } of sources) {
      const receipt = batchCache.get(slot)
      if (!receipt) throw new Error('链接源缓存未全部准备完成。')
      links[slot - 1] = refreshedLink(receipt, links[slot - 1]!, target, false)
    }
    workbook.externalLinks = normalizeWorkbookExternalLinks({ ...current, links })
    return
  }
  if (change.kind === 'refreshAll') {
    validateExternalRefreshSources(links, change.sources)
    if (!batchCache || batchCache.size !== change.sources.length) throw new Error('链接源缓存未全部准备完成。')
    for (const source of change.sources) {
      const receipt = batchCache.get(source.slot), previous = links[source.slot - 1]!
      if (!receipt) throw new Error('链接源缓存未全部准备完成。')
      links[source.slot - 1] = refreshedLink(receipt, previous,
        workbookExternalLinkTarget(previous) ?? targetPath({ kind: 'refresh', ...source }), false)
    }
    workbook.externalLinks = normalizeWorkbookExternalLinks({ ...current, links })
    return
  }
  if (!cache) throw new Error('更新外部链接需要明确选择源工作簿。')
  if (change.kind === 'attach') {
    const target = targetPath(change), relationshipId = 'rIdExternalBook'
    if (links.some(link => workbookExternalLinkTarget(link) === target)) throw new Error('已存在同一路径的工作簿链接，请更新已有条目。')
    links.push({ ...cache, relationshipId, relationships: [{ id: relationshipId, kind: EXTERNAL_LINK_PATH_TYPE, target }] })
  } else {
    const previous = links[change.slot - 1]
    if (!Number.isSafeInteger(change.slot) || change.slot < 1 || !previous || previous.opaqueXml !== undefined) throw new RangeError('外部工作簿链接不再存在或不是普通工作簿链接。')
    const previousTarget = workbookExternalLinkTarget(previous)
    const target = change.kind === 'changeSource' || previousTarget === undefined ? targetPath(change) : previousTarget
    links[change.slot - 1] = refreshedLink(cache, previous, target, change.kind === 'changeSource')
  }
  workbook.externalLinks = normalizeWorkbookExternalLinks({ ...current, links })
}
