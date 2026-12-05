import { createBlankSheet, createCell, type SpreadsheetSheet, type WorkbookModel } from '../../domain/model.ts'
import { workbookLinkQualifier, type WorkbookExternalCell, type WorkbookExternalLink, type WorkbookExternalLinks } from '../../domain/sheet-external-links.ts'
import { parseFormula } from './formula-parser.ts'
import type { FormulaNode } from './formula-types.ts'

// These sheets exist only inside the formula resolver: never insert them into a
// model, Canvas, worksheet tabs, collaboration snapshot or formula writeback.
const sources = new WeakMap<WorkbookExternalLinks, Map<string, SpreadsheetSheet | null>>()
const linkedSheetPrefix = '\u0000linked-workbook:'

function readableExternalSheetCache(link: WorkbookExternalLink | undefined, sheetId: number) {
  if (!link?.sheetNames[sheetId] || link.opaqueXml !== undefined) return
  const cache = link.sheets.find(sheet => sheet.sheetId === sheetId)
  return cache && (!cache.refreshError || cache.cells.length) ? cache : undefined
}

/** Check a projected sheet's identity without materializing or reading cached cells. */
export function hasFormulaExternalSheetId(book: WorkbookModel, id: string): boolean {
  if (!id.startsWith(linkedSheetPrefix)) return false
  const match = /^([1-9]\d{0,6}):(0|[1-9]\d{0,4})$/u.exec(id.slice(linkedSheetPrefix.length))
  return !!match && !!readableExternalSheetCache(book.externalLinks?.links[Number(match[1]) - 1], Number(match[2]))
}

function linkedScalar(cell: WorkbookExternalCell): { value: import('../../domain/model.ts').CellScalar; type: string } {
  if (cell.value === undefined || cell.value === '' && (cell.kind === 'n' || cell.kind === 'b')) return { value: null, type: 'empty' }
  if (cell.kind === 'n') return { value: Number(cell.value), type: 'number' }
  if (cell.kind === 'b') return { value: /^(1|true)$/.test(cell.value.trim()), type: 'boolean' }
  if (cell.kind === 'e' || cell.kind === 's') return { value: cell.kind === 's' ? '#REF!' : cell.value, type: 'error' }
  return { value: cell.value, type: 'string' }
}

/** Lazy sparse projection for existing Engine/Worker reference resolution. */
export function resolveFormulaExternalSheet(book: WorkbookModel, qualifier: string): SpreadsheetSheet | undefined {
  const source = workbookLinkQualifier(qualifier), links = book.externalLinks
  if (!source?.sheetName || !links) return undefined
  const key = `[${source.slot}]${source.sheetName.toLowerCase()}`
  let memo = sources.get(links)
  if (!memo) { memo = new Map(); sources.set(links, memo) }
  const existing = memo.get(key)
  if (existing !== undefined) return existing ?? undefined
  const link = links.links[source.slot - 1]
  const sheetId = link?.sheetNames.findIndex(name => name.toLowerCase() === source.sheetName.toLowerCase()) ?? -1
  const cache = readableExternalSheetCache(link, sheetId)
  if (!link || !cache) { memo.set(key, null); return undefined }
  const label = `[${source.slot}]${link.sheetNames[sheetId]}`
  const sheet = { ...createBlankSheet(label), id: `${linkedSheetPrefix}${source.slot}:${sheetId}`, rowCount: 1_048_576, columnCount: 16_384,
    cells: Object.create(null) as SpreadsheetSheet['cells'] }
  for (const cell of cache.cells) {
    const { value, type } = linkedScalar(cell), model = createCell(cell.row, cell.col, value)
    model.dataType = type
    sheet.cells[model.id] = model
  }
  memo.set(key, sheet)
  return sheet
}

/** Resolve high-fidelity native name operands that are scalars or A1 areas.
 * A source name containing arbitrary expressions must not execute as a local name. */
export function resolveFormulaExternalName(book: WorkbookModel, scope: string, name: string): FormulaNode {
  const source = workbookLinkQualifier(scope), link = source && book.externalLinks?.links[source.slot - 1]
  if (!source || !link || link.opaqueXml !== undefined) return { kind: 'error', code: '#REF!' }
  const named = (candidate: { name: string }) => candidate.name.toLowerCase() === name.toLowerCase()
  const sheetId = source.sheetName ? link.sheetNames.findIndex(sheet => sheet.toLowerCase() === source.sheetName.toLowerCase()) : undefined
  if (sheetId === -1) return { kind: 'error', code: '#REF!' }
  const definition = (sheetId === undefined ? undefined : link.definedNames.find(item => item.sheetId === sheetId && named(item)))
    ?? link.definedNames.find(item => item.sheetId === undefined && named(item))
  if (!definition?.refersTo) return { kind: 'error', code: '#NAME?' }
  try {
    const node = parseFormula(definition.refersTo)
    if (node.kind === 'literal' || node.kind === 'error') return node
    if (node.kind !== 'reference' && node.kind !== 'range') return { kind: 'error', code: '#NAME?' }
    const name = node.reference.sheetName ?? (sheetId === undefined ? undefined : link.sheetNames[sheetId])
    if (!name || workbookLinkQualifier(name)) return { kind: 'error', code: '#REF!' }
    const sheetName = `[${source.slot}]${name}`
    if (node.kind === 'reference') return { ...node, reference: { ...node.reference, sheetName } }
    return { ...node, reference: { ...node.reference, sheetName,
      start: { ...node.reference.start, sheetName }, end: { ...node.reference.end, sheetName } } }
  } catch { return { kind: 'error', code: '#REF!' } }
}
