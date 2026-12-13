import type { CellRange, SpreadsheetCell, WorkbookModel } from '../../domain/model.ts'
import type { WorkbookExternalLink } from '../../domain/sheet-external-links.ts'
import { EXTERNAL_LINK_PATH_TYPE } from '../../domain/sheet-external-links.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { formatFormulaSheetQualifier, mapFormulaReferenceAreas } from '../formula/formula-reference-areas.ts'
import { mapExternalFormulaSlots } from '../formula/formula-external-slots.ts'
import { indexFormulaDefinedNames, resolveFormulaDefinedName, type FormulaDefinedName } from '../formula/formula-defined-names.ts'
import { mapFormulaIdentifiers } from '../formula/formula-identifiers.ts'
import { mapFormulaTableReferences } from '../formula/formula-table-rename.ts'
import { resolveFormulaStructuredRange } from '../formula/formula-structured-references.ts'
import { rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { sheetRangeContainsCell } from './sheet-range-command.ts'
import { rebindExternalWorkbookLinks } from './sheet-external-link-rebind.ts'
import { sheetClipboardLinkTargetName } from './sheet-clipboard-external-links.ts'
import { parseSheetHyperlinkTarget, sheetHyperlinkTargetIncludesSelection } from './sheet-hyperlink.ts'
import { mapSparklineReferences } from '../sparkline/sparkline-references.ts'
import { rewriteSheetClipboardLinks, type SheetClipboardMove } from './sheet-clipboard-references.ts'

const same = (a: string | undefined, b: string | undefined) => a?.toLowerCase() === b?.toLowerCase()
const contains = (outer: CellRange, inner: CellRange) => sheetRangeContainsCell(outer, inner.startRow, inner.startCol)
  && sheetRangeContainsCell(outer, inner.endRow, inner.endCol)
const column = (value: number) => {
  let result = ''
  for (let index = value; index >= 0; index = Math.floor(index / 26) - 1) result = String.fromCharCode(65 + index % 26) + result
  return result
}
const address = (range: CellRange) => `${column(range.startCol)}${range.startRow + 1}:${column(range.endCol)}${range.endRow + 1}`

/** ONLYOFFICE 99dbe255 sdkjs/cell/sdk-all.js yXd/l9i binds a cut to its live
 * editor. The multi-workbook adaptation below keeps two independent catalogs;
 * it does not manufacture a combined workbook or trust portable source IDs. */
export function createCrossWorkbookCutReferences(source: WorkbookModel, destination: WorkbookModel,
  move: SheetClipboardMove, sourceCandidate: WorkbookModel, targetCandidate: WorkbookModel,
  sourceCache: WorkbookExternalLink, targetCache: WorkbookExternalLink) {
  const names = indexFormulaDefinedNames(source), targetNames = indexFormulaDefinedNames(destination)
  const imported = new Map<string, string>(), pending: Array<{ original: FormulaDefinedName; record: Record<string, unknown> }> = []
  const used = new Set([...targetNames.values()].map(name => name.name.toLowerCase()))
  for (const table of destination.tables ?? []) used.add(table.name.toLowerCase())
  for (const table of source.tables ?? []) used.add(table.name.toLowerCase())
  const rowDelta = move.targetRange.startRow - move.sourceRange.startRow, colDelta = move.targetRange.startCol - move.sourceRange.startCol
  const relocated = (range: CellRange): CellRange => ({ startRow: range.startRow + rowDelta, endRow: range.endRow + rowDelta,
    startCol: range.startCol + colDelta, endCol: range.endCol + colDelta })
  const available = new Map((source.externalLinks?.links ?? []).map((link, index) => [index + 1, link]))
  const externalSlots = new Map<number, number | null>()
  let sourceSlot: number | undefined, targetSlot: number | undefined
  const attach = (owner: WorkbookModel, remote: WorkbookModel, cache: WorkbookExternalLink): number => {
    const relationshipId = 'rIdExternalBook', link = { ...cloneModel(cache), relationshipId,
      relationships: [{ id: relationshipId, kind: EXTERNAL_LINK_PATH_TYPE, target: encodeURIComponent(sheetClipboardLinkTargetName(remote.name)) }] }
    const rebound = rebindExternalWorkbookLinks(owner, [1], new Map([[1, link]]), false)
    owner.externalLinks = rebound.catalog
    return rebound.slots.get(1)!
  }
  const sourceQualifier = (sheet: string) => `[${sourceSlot ??= attach(targetCandidate, source, sourceCache)}]${sheet}`
  const targetQualifier = (sheet: string) => `[${targetSlot ??= attach(sourceCandidate, destination, targetCache)}]${sheet}`
  const importName = (definition: FormulaDefinedName): string => {
    const previous = imported.get(definition.identity)
    if (previous) return previous
    if (imported.size >= 8192) throw new RangeError('跨簿剪切的名称依赖超过容量。')
    let name = definition.name, suffix = 1
    while (used.has(name.toLowerCase())) { const tail = `_move${suffix++}`; name = `${definition.name.slice(0, 255 - tail.length)}${tail}` }
    used.add(name.toLowerCase()); imported.set(definition.identity, name)
    const record: Record<string, unknown> = { ...cloneModel(definition.record), name, refersTo: definition.expression ?? '#REF!' }
    // A fresh global identity prevents a foreign sheet ID/localSheetId from
    // resolving to a coincidentally equal target scope. Native extension fields remain.
    for (const key of ['id', 'sheetId', 'subUnitId', 'sheet', 'sheetName', 'localSheetId', 'formulaOrRefString']) delete record[key]
    record.id = `clipboard-name-${crypto.randomUUID()}`
    const metadata = targetCandidate.metadata ??= {}, definitions = metadata.definedNames
    if (definitions !== undefined && !Array.isArray(definitions)) throw new TypeError('目标定义名称目录无效。')
    metadata.definedNames = [...(definitions as unknown[] | undefined ?? []), record]
    pending.push({ original: definition, record }); return name
  }
  function formula(input: string, owner: string, moved: boolean, cell?: { row: number; col: number }): string {
    let value = input
    // Bind authored external numbers before introducing either new workbook
    // link. Rewriting them afterwards would reinterpret destination-local slots.
    if (moved) value = mapExternalFormulaSlots(value, slot => {
      if (!externalSlots.has(slot)) {
        const rebound = rebindExternalWorkbookLinks(targetCandidate, [slot], available, false)
        targetCandidate.externalLinks = rebound.catalog; externalSlots.set(slot, rebound.slots.get(slot) ?? null)
      }
      return externalSlots.get(slot)
    })
    const ownerSheet = source.sheets.find(sheet => same(sheet.name, owner))
    // Imported names are queued rather than recursively expanded; cycles keep
    // their identities and are diagnosed by the existing formula engine.
    if (moved) value = mapFormulaIdentifiers(value, token => {
      if (token.external || token.threeDimensional || token.kind === 'table') return
      const scope = token.sheetName ? source.sheets.find(sheet => same(sheet.name, token.sheetName)) : ownerSheet
      const definition = scope && resolveFormulaDefinedName(names, token.name, scope.id)
      if (definition) return { name: importName(definition), sheetName: move.targetSheetName }
    })
    // Temporarily hold transformed table operands so the A1 pass cannot move
    // them again. Nonmoving local tables in moved formulas retain source data.
    const patches: string[] = []
    let marker = '\u0000\u0001'
    while (value.includes(marker)) marker += '\u0001'
    for (const table of source.tables ?? []) {
      const movingTable = table.sheetId === move.sourceSheetId && contains(move.sourceRange, table.range)
      if (movingTable && moved || !movingTable && !moved) continue
      value = mapFormulaTableReferences(value, table.name, token => {
        const scope = source.sheets.find(sheet => sheet.id === table.sheetId)!
        if (token.sheetName && !same(token.sheetName, scope.name)) return token.source
        const range = resolveFormulaStructuredRange(source, table, token.specifier ?? '[#Data]', cell && { row: cell.row, column: cell.col })
        if (!range) throw new Error('跨簿剪切的结构化引用范围无法解析。')
        const target = movingTable ? relocated(range) : range
        const qualifier = movingTable ? targetQualifier(move.targetSheetName) : sourceQualifier(scope.name)
        const reference = `${formatFormulaSheetQualifier(qualifier)}$${column(target.startCol)}$${target.startRow + 1}:$${column(target.endCol)}$${target.endRow + 1}`
        return `${marker}${patches.push(reference) - 1}${marker}`
      }, sheetName => {
        const scope = sheetName ? source.sheets.find(sheet => same(sheet.name, sheetName)) : ownerSheet
        return !scope || !resolveFormulaDefinedName(names, table.name, scope.id)
      }, !!cell && table.sheetId === ownerSheet?.id && sheetRangeContainsCell(table.range, cell.row, cell.col))
    }
    value = mapFormulaReferenceAreas(value, area => {
      if (area.external) return { ...area }
      const before = area.sheetName ?? owner, end = area.endSheetName ?? before
      const range = { startRow: Math.min(area.startRow, area.endRow), endRow: Math.max(area.startRow, area.endRow),
        startCol: Math.min(area.startColumn, area.endColumn), endCol: Math.max(area.startColumn, area.endColumn) }
      const transferred = !area.threeDimensional && same(before, end) && same(before, move.sourceSheetName) && contains(move.sourceRange, range)
      if (!moved && !transferred) return { ...area }
      const nextOwner = transferred ? moved ? move.targetSheetName : targetQualifier(move.targetSheetName) : sourceQualifier(before)
      const next = { ...area, qualifier: formatFormulaSheetQualifier(nextOwner), sheetName: nextOwner,
        external: !transferred || !moved,
        ...(transferred ? { startRow: area.startRow + rowDelta, endRow: area.endRow + rowDelta,
          startColumn: area.startColumn + colDelta, endColumn: area.endColumn + colDelta } : {}) }
      if (area.endQualifier) {
        const endOwner = transferred ? nextOwner : sourceQualifier(end)
        next.endQualifier = formatFormulaSheetQualifier(endOwner); next.endSheetName = endOwner
      }
      return next
    })
    return patches.length ? value.split(marker).map((part, index) => index % 2 ? patches[Number(part)]! : part).join('') : value
  }
  function hyperlink(value: string, moved: boolean): string {
    const link = parseSheetHyperlinkTarget(value, source)
    if (link?.type !== 'internal' || link.unitId && link.unitId !== source.id) return value
    if (!sheetHyperlinkTargetIncludesSelection(value)) {
      if (!moved || !source.id) return value
      return `#${new URLSearchParams({ gid: link.sheetId, unitid: source.id })}`
    }
    const transferred = !link.definedNameId && link.sheetId === move.sourceSheetId && contains(move.sourceRange, link.range)
    if (!transferred && !moved) return value
    const params = link.definedNameId ? new URLSearchParams({ rangeid: link.definedNameId,
      ...(link.definedNameScopeId ? { gid: link.definedNameScopeId } : {}) })
      : new URLSearchParams({ gid: transferred ? move.targetSheetId : link.sheetId, range: address(transferred ? relocated(link.range) : link.range) })
    if (transferred ? !moved : moved) params.set('unitid', transferred ? destination.id! : source.id!)
    return `#${params}`
  }
  function cell(value: SpreadsheetCell, owner: string, moved: boolean, originalPosition = value): void {
    if (value.formula) rewriteFormulaImportCell(value, formula(value.formula, owner, moved, originalPosition))
    if (value.sparkline) value.sparkline = mapSparklineReferences(value.sparkline, text => formula(text, owner, moved, originalPosition))
    rewriteSheetClipboardLinks(value, url => hyperlink(url, moved))
  }
  let completedNames = 0
  function finishNames(): void {
    while (completedNames < pending.length) {
      const { original, record } = pending[completedNames++]!, owner = source.sheets.find(sheet => sheet.id === original.defaultOwner)
      record.refersTo = original.expression && owner ? formula(original.expression, owner.name, true) : '#REF!'
    }
  }
  return { formula, cell, hyperlink, finishNames, sourceSlot: () => sourceSlot, targetSlot: () => targetSlot }
}
