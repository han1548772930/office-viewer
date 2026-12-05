import { createCell, type SpreadsheetCell, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { EXTERNAL_LINK_PATH_TYPE, normalizeWorkbookExternalLinks, workbookExternalLinkTarget,
  WORKBOOK_EXTERNAL_LINK_LIMIT, type WorkbookExternalLink, type WorkbookExternalLinks } from '../../domain/sheet-external-links.ts'
import { mapConditionalFormatFormulas } from '../conditional-formatting/conditional-format-formulas.ts'
import { mapExternalFormulaSlots } from '../formula/formula-external-slots.ts'
import { rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { formatFormulaSheetQualifier } from '../formula/formula-reference-areas.ts'
import { canNativeWorkbookStructure } from '../sheet-protection/workbook-native-capabilities.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { externalWorkbookCacheCell } from './sheet-external-link-service.ts'
import { sheetRangesIntersect } from './sheet-range-command.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import type { SheetClipboardTargetGeometry } from './sheet-clipboard-target.ts'
import type { SheetPasteMode } from './sheet-paste.ts'

const hasSlot = /\[[1-9]\d{0,6}\]/u
const copyResources = (mode: SheetPasteMode) => mode === 'all' || mode === 'exceptBorders'
const copyFormulas = (mode: SheetPasteMode) => copyResources(mode) || mode === 'formulas'

function mapCopiedFormulas(snapshot: SheetClipboardSnapshot, mode: SheetPasteMode,
  transform: (formula: string) => string, write: boolean): void {
  const map = (formula: string) => hasSlot.test(formula) ? transform(formula) : formula
  if (copyFormulas(mode)) for (const cell of Object.values(snapshot.cells)) {
    if (cell.formula) {
      const formula = map(cell.formula)
      if (write && formula !== cell.formula) rewriteFormulaImportCell(cell, formula)
    }
    if (copyResources(mode) && cell.sparkline) {
      const range = map(cell.sparkline.sourceRange)
      if (write) cell.sparkline.sourceRange = range
    }
  }
  if (!copyResources(mode)) return
  for (const rule of snapshot.dataValidations ?? []) for (const key of ['formula1', 'formula2'] as const) {
    const formula = rule[key]
    if (!formula || key === 'formula1' && (rule.type === 'list' || rule.type === 'listMultiple') && !formula.startsWith('=')) continue
    const expression = map(formula)
    if (write) rule[key] = expression
  }
  if (snapshot.conditionalFormats?.length) {
    const rules = snapshot.conditionalFormats.map(rule => mapConditionalFormatFormulas(rule, map))
    if (write) snapshot.conditionalFormats = rules
  }
  for (const table of snapshot.workbookResources?.tables ?? []) for (const column of table.columns) {
    for (const key of ['formula', 'totalsRowFormula'] as const) {
      const formula = column[key], expression = formula && map(formula)
      if (write && formula !== expression) { column[key] = expression; delete table.officeSource }
    }
    const saved = table.totalsRowSource?.columns[column.id]
    if (saved?.cell.formula) {
      const formula = map(saved.cell.formula)
      if (write && formula !== saved.cell.formula) {
        rewriteFormulaImportCell(saved.cell, formula); saved.columnFormula = column.totalsRowFormula; delete table.officeSource
      }
    }
  }
}

/** Keep the native catalog subset in the instance clipboard; never publish it as system clipboard HTML. */
export function captureSheetClipboardExternalFormulas(workbook: WorkbookModel, snapshot: SheetClipboardSnapshot): SheetClipboardSnapshot['externalFormulaLinks'] {
  const catalog = workbook.externalLinks?.links
  if (!catalog?.length || snapshot.copyType !== 'copy') return undefined
  const slots = new Set<number>()
  mapCopiedFormulas(snapshot, snapshot.formulaOnly ? 'formulas' : 'all', formula => mapExternalFormulaSlots(formula, slot => {
    slots.add(slot); return undefined
  }), false)
  const captured = [...slots].sort((a, b) => a - b).flatMap(slot => {
    const link = catalog[slot - 1]
    if (!link || link.opaqueXml !== undefined || !workbookExternalLinkTarget(link)) return []
    return [{ slot, link: cloneModel(link) }]
  })
  return captured.length ? captured : undefined
}

export function assertSheetClipboardExternalFormulas(snapshot: SheetClipboardSnapshot): void {
  const entries = snapshot.externalFormulaLinks
  if (entries === undefined) return
  if (!snapshot.source || snapshot.copyType !== 'copy' || snapshot.externalFormat || snapshot.portable || !Array.isArray(entries)
    || entries.length > WORKBOOK_EXTERNAL_LINK_LIMIT) throw new TypeError('剪贴板中的外部公式来源无效。')
  const seen = new Set<number>()
  for (const entry of entries) {
    if (!entry || !Number.isSafeInteger(entry.slot) || entry.slot < 1 || entry.slot > WORKBOOK_EXTERNAL_LINK_LIMIT || seen.has(entry.slot)
      || !entry.link || entry.link.opaqueXml !== undefined) throw new TypeError('剪贴板中的外部链接编号无效。')
    seen.add(entry.slot)
  }
  const normalized = normalizeWorkbookExternalLinks({ links: entries.map(entry => entry.link) })
  if (normalized.links.some(link => !workbookExternalLinkTarget(link))) throw new TypeError('剪贴板中的外部链接缺少工作簿来源。')
}

/** External slot numbers are workbook-local, not portable formula syntax. */
export function rebindCopiedExternalFormulas(destination: WorkbookModel, snapshot: SheetClipboardSnapshot, mode: SheetPasteMode): {
  snapshot: SheetClipboardSnapshot; catalog: WorkbookExternalLinks | undefined
} {
  const current = destination.externalLinks
  // A cut is recaptured from the live workbook by the planner, so its slot numbers are already current.
  if (!copyFormulas(mode) || snapshot.copyType === 'cut') return { snapshot, catalog: current }
  const required = new Set<number>()
  mapCopiedFormulas(snapshot, mode, formula => mapExternalFormulaSlots(formula, slot => { required.add(slot); return undefined }), false)
  if (!required.size) return { snapshot, catalog: current }
  const available = new Map(snapshot.externalFormulaLinks?.map(entry => [entry.slot, entry.link]))
  const slots = new Map<number, number | null>(), links = [...current?.links ?? []]
  const sameWorkbook = !snapshot.portable && snapshot.source?.unitId === destination.id
  const address = (link: WorkbookExternalLink) => link.opaqueXml === undefined ? workbookExternalLinkTarget(link) : undefined
  const identity = (link: WorkbookExternalLink) => JSON.stringify([link.relationshipId, link.relationships,
    link.sheetNames, link.definedNames, link.sheets])
  const byAddress = new Map<string, number[]>()
  for (const [index, link] of links.entries()) {
    const target = address(link)
    if (target === undefined) continue
    const matches = byAddress.get(target) ?? []
    matches.push(index + 1); byAddress.set(target, matches)
  }
  for (const slot of required) {
    const link = available.get(slot), target = link && address(link)
    if (!link || target === undefined) { slots.set(slot, null); continue }
    const candidates = byAddress.get(target) ?? []
    // Same-workbook refresh changes the cache, not the source address. With duplicate
    // addresses, require a unique exact match; never bind by the copied number alone.
    if (sameWorkbook && candidates.length === 1) { slots.set(slot, candidates[0]!); continue }
    const key = identity(link), matches = candidates.filter(candidate => identity(links[candidate - 1]!) === key)
    if (matches.length === 1 || !sameWorkbook && matches.length) { slots.set(slot, matches[0]!); continue }
    // A disconnected or changed source in this workbook must not be silently added back.
    if (sameWorkbook) { slots.set(slot, null); continue }
    if (!canNativeWorkbookStructure(destination)) throw new Error('工作簿结构已保护，不能粘贴需要新外部链接的公式。')
    if (links.length >= WORKBOOK_EXTERNAL_LINK_LIMIT) throw new RangeError('工作簿外部链接数量超出容量。')
    links.push(link); slots.set(slot, links.length); byAddress.set(target, [...candidates, links.length])
  }
  const catalog = links.length === (current?.links.length ?? 0) ? current : normalizeWorkbookExternalLinks({ ...current, links })
  if ([...slots].every(([previous, next]) => previous === next)) return { snapshot, catalog }
  const rebound = cloneModel(snapshot)
  mapCopiedFormulas(rebound, mode, formula => mapExternalFormulaSlots(formula, slot => slots.get(slot)), true)
  return { snapshot: rebound, catalog }
}

export function sheetClipboardLinkTargetName(name: string): string {
  if (!name.trim() || name.length > 255 || /[\u0000-\u001f/\\:*?"<>|]/u.test(name) || name === '.' || name === '..') {
    throw new TypeError('请先为源工作簿设置有效的文件名。')
  }
  return /\.(?:xlsx|xlsm|xlsb|xls|ods|xml)$/iu.test(name) ? name : `${name}.xlsx`
}

function absoluteColumn(column: number): string {
  let letters = ''
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + (n - 1) % 26) + letters
  return `$${letters}`
}

/** ONLYOFFICE web-apps f79972a: UsageInstructions/AddExternalLinks.htm, Paste link.
 * The native XLSX link uses a numbered catalog slot instead of display filename. */
export function planSheetClipboardPasteLink(workbook: WorkbookModel, snapshot: SheetClipboardSnapshot, geometry: SheetClipboardTargetGeometry,
  destinationSheetId: string, userId: string, authorizedSourceName?: string): { cell(row: number, col: number): SpreadsheetCell; catalog: WorkbookExternalLinks | undefined } {
  const source = snapshot.source
  if (!source || snapshot.copyType !== 'copy' || snapshot.formulaOnly || snapshot.externalFormat || snapshot.portable) throw new TypeError('只能粘贴普通复制的工作表链接。')
  const current = workbook.externalLinks
  const make = (name: string, catalog = current) => ({ catalog, cell(row: number, col: number) {
    const cell = createCell(row, col, null)
    cell.formula = `=${formatFormulaSheetQualifier(name)}${absoluteColumn(snapshot.columns[col]!)}$${snapshot.rows[row]! + 1}`
    cell.dataType = 'formula'
    return cell
  } })
  if (source.unitId === workbook.id) {
    const sheet = workbook.sheets.find(sheet => sheet.id === source.sheetId)
    if (!sheet) throw new Error('复制的工作表已移除。')
    if (!canViewWorksheetProtection(sheet, userId) || !canViewProtectedRanges(sheet, [source.range], userId)) throw new Error('当前用户没有读取链接源的权限。')
    if (source.sheetId === destinationSheetId && geometry.ranges.some(range => sheetRangesIntersect(range, source.range))) {
      throw new RangeError('链接粘贴区域不能覆盖同一工作表中的源区域。')
    }
    return make(sheet.name)
  }
  if (!authorizedSourceName) throw new Error('请在同一工作台中打开并复制源工作簿。')
  if (!canNativeWorkbookStructure(workbook)) throw new Error('工作簿结构已保护，不能粘贴外部工作簿链接。')
  const target = encodeURIComponent(sheetClipboardLinkTargetName(authorizedSourceName)), links = [...current?.links ?? []]
  const matching = links.flatMap((entry, index) => entry.opaqueXml === undefined && workbookExternalLinkTarget(entry) === target ? [index] : [])
  if (matching.length > 1) throw new Error('该文件名对应多个链接，请先在外部链接面板中消除歧义。')
  const index = matching[0] ?? links.length, original = links[index]
  const relationshipId = 'rIdExternalBook'
  const entry: WorkbookExternalLink = original ? { ...original, sheetNames: [...original.sheetNames], sheets: [...original.sheets] }
    : { relationshipId, relationships: [{ id: relationshipId, kind: EXTERNAL_LINK_PATH_TYPE, target }], sheetNames: [], sheets: [], definedNames: [] }
  const existingSheet = entry.sheetNames.findIndex(name => name.toLowerCase() === source.sheetName.toLowerCase())
  const sheetId = existingSheet < 0 ? entry.sheetNames.push(source.sheetName) - 1 : existingSheet
  const sheetIndex = entry.sheets.findIndex(sheet => sheet.sheetId === sheetId)
  const rows = new Set(snapshot.rows), columns = new Set(snapshot.columns)
  const cells = entry.sheets[sheetIndex]?.cells.filter(cell => !rows.has(cell.row) || !columns.has(cell.col)) ?? []
  for (const cell of Object.values(snapshot.cells)) {
    const cache = externalWorkbookCacheCell(cell)
    if (cache) cells.push({ ...cache, row: snapshot.rows[cell.row]!, col: snapshot.columns[cell.col]! })
  }
  if (sheetIndex < 0) entry.sheets.push({ sheetId, cells })
  else entry.sheets[sheetIndex] = { sheetId, cells }
  links[index] = entry
  return make(`[${index + 1}]${source.sheetName}`, normalizeWorkbookExternalLinks({ ...current, links }))
}
