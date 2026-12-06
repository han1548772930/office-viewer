import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { EXTERNAL_LINK_PATH_TYPE, normalizeWorkbookExternalLinks, workbookExternalLinkTarget,
  type WorkbookExternalCell, type WorkbookExternalLink, type WorkbookExternalLinks } from '../../domain/sheet-external-links.ts'
import { mapFormulaReferenceAreas, formatFormulaSheetQualifier, type FormulaReferenceArea } from '../formula/formula-reference-areas.ts'
import { canNativeWorkbookStructure } from '../sheet-protection/workbook-native-capabilities.ts'
import { sheetClipboardLinkTargetName } from './sheet-clipboard-external-links.ts'

export interface SheetExternalFormulaLocation {
  filename: string
  sheetName: string
  range: CellRange
}

export interface SheetExternalFormulaRange extends SheetExternalFormulaLocation {
  cells: readonly WorkbookExternalCell[]
  textUnits: number
}

export interface SheetExternalFormulaCommit {
  formula: string
  catalog: WorkbookExternalLinks
}

export function sheetExternalFormulaFilename(name: string): string {
  const filename = sheetClipboardLinkTargetName(name)
  if (/[\[\]]/u.test(filename)) throw new TypeError('外部公式源工作簿文件名不能包含方括号。')
  return filename
}

export function sheetExternalFormulaRangeContains(outer: CellRange, inner: CellRange): boolean {
  return outer.startRow <= inner.startRow && outer.endRow >= inner.endRow && outer.startCol <= inner.startCol && outer.endCol >= inner.endCol
}

function areaRange(area: FormulaReferenceArea): CellRange {
  return { startRow: Math.min(area.startRow, area.endRow), endRow: Math.max(area.startRow, area.endRow),
    startCol: Math.min(area.startColumn, area.endColumn), endCol: Math.max(area.startColumn, area.endColumn) }
}

function relativeTargetName(target: string | undefined): string | undefined {
  if (!target) return undefined
  try { target = decodeURIComponent(target) } catch { return undefined }
  return /[/\\:]/u.test(target) ? undefined : target.toLowerCase()
}

function cacheRange(link: WorkbookExternalLink, pick: SheetExternalFormulaRange, range: CellRange): string {
  const matching = link.sheetNames.findIndex(name => name.toLowerCase() === pick.sheetName.toLowerCase())
  const sheetId = matching < 0 ? link.sheetNames.push(pick.sheetName) - 1 : matching
  const index = link.sheets.findIndex(sheet => sheet.sheetId === sheetId)
  const previous = link.sheets[index]
  const contains = ({ row, col }: WorkbookExternalCell) => row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol
  const cells = [...(previous?.cells.filter(cell => !contains(cell)) ?? []), ...pick.cells.filter(contains)]
  if (index < 0) link.sheets.push({ sheetId, cells })
  else link.sheets[index] = { sheetId, cells }
  return link.sheetNames[sheetId]!
}

function mapPickedExternalFormula<T extends SheetExternalFormulaLocation>(formula: string, picks: readonly T[],
  qualify: (pick: T, range: CellRange) => string): string {
  if (!picks.length) return formula
  const picksByFilename = new Map<string, T[]>()
  for (const pick of picks) {
    const filename = pick.filename.toLowerCase(), entries = picksByFilename.get(filename) ?? []
    entries.push(pick); picksByFilename.set(filename, entries)
  }
  return mapFormulaReferenceAreas(formula, area => {
    const match = area.sheetName && /^\[([^\]]+)\](.+)$/u.exec(area.sheetName)
    const matchingPicks = match && picksByFilename.get(match[1]!.toLowerCase())
    if (!area.external || !matchingPicks) return area
    const sheetName = match[2]!.toLowerCase(), range = areaRange(area)
    if (area.threeDimensional || area.endSheetName && area.sheetName!.toLowerCase() !== area.endSheetName.toLowerCase()) {
      throw new Error('请选择同一源工作表内的区域。')
    }
    const pick = [...matchingPicks].reverse().find(candidate => candidate.sheetName.toLowerCase() === sheetName
      && sheetExternalFormulaRangeContains(candidate.range, range))
    if (!pick) throw new Error('外部公式的源区域已改变，请重新选取。')
    const qualifier = qualify(pick, range), escaped = formatFormulaSheetQualifier(qualifier)
    return { ...area, sheetName: qualifier, qualifier: escaped,
      ...(area.endSheetName ? { endSheetName: qualifier, endQualifier: escaped } : {}) }
  })
}

/** Parse a function draft without persisting numeric catalog slots in its text fields. */
export function sheetExternalFormulaForSyntax(formula: string, picks: readonly SheetExternalFormulaLocation[] = []): string {
  return mapPickedExternalFormula(formula, picks, pick => `[1]${pick.sheetName}`)
}

/** web-apps f79972a, help/en/UsageInstructions/AddExternalLinks.htm.
 * The editor shows the selected filename. Native formulas address its persisted XLSX catalog slot. */
export function prepareSheetExternalFormula(workbook: WorkbookModel, formula: string, picks: readonly SheetExternalFormulaRange[],
  assertSource: (pick: SheetExternalFormulaRange, range: CellRange) => void): SheetExternalFormulaCommit | undefined {
  if (!formula.trimStart().startsWith('=') || !picks.length) return undefined
  const current = workbook.externalLinks
  const links = [...(current?.links ?? [])], updated = new Set<number>()
  const canonical = mapPickedExternalFormula(formula, picks, (pick, range) => {
    assertSource(pick, range)
    if (!canNativeWorkbookStructure(workbook)) throw new Error('工作簿结构已保护，不能修改外部工作簿链接。')
    const name = pick.filename.toLowerCase()
    const matching = links.flatMap((entry, index) => relativeTargetName(workbookExternalLinkTarget(entry)) === name ? [index] : [])
    if (matching.length > 1 || matching.length === 1 && links[matching[0]!]!.opaqueXml !== undefined) {
      throw new Error('该文件名对应多个或不可编辑的链接，请先检查外部链接。')
    }
    const index = matching[0] ?? links.length, existing = links[index]
    if (!updated.has(index)) {
      const relationshipId = 'rIdExternalBook'
      links[index] = existing ? { ...existing, sheetNames: [...existing.sheetNames], sheets: [...existing.sheets] }
        : { relationshipId, relationships: [{ id: relationshipId, kind: EXTERNAL_LINK_PATH_TYPE, target: encodeURIComponent(pick.filename) }],
          sheetNames: [], sheets: [], definedNames: [] }
      updated.add(index)
    }
    return `[${index + 1}]${cacheRange(links[index]!, pick, range)}`
  })
  return updated.size ? { formula: canonical, catalog: normalizeWorkbookExternalLinks({ ...current, links }) } : undefined
}
