/** Native cache DTO. `links[0]` is the `[1]` operand in workbook formulas. */
export type WorkbookLinkUpdateMode = 'userSet' | 'always' | 'never'
export interface WorkbookExternalLinks { updateMode?: WorkbookLinkUpdateMode; links: WorkbookExternalLink[] }
export interface WorkbookExternalLink {
  relationshipId?: string
  relationships: WorkbookExternalRelationship[]
  sheetNames: string[]
  definedNames: WorkbookExternalName[]
  tables?: WorkbookExternalTable[]
  sheets: WorkbookExternalSheet[]
  opaqueXml?: string
}
/** A readable external table footprint. Sheet IDs are indices into this link's directory. */
export interface WorkbookExternalTable {
  name: string; sheetId: number
  startRow: number; endRow: number; startCol: number
  showHeaderRow: boolean; showTotalsRow: boolean; columns: string[]
}
export interface WorkbookExternalRelationship { id: string; kind: string; target: string }
export interface WorkbookExternalName { name: string; refersTo?: string; sheetId?: number }
/** Input alias only. Normalization stores one native expression, never two competing ones. */
export interface WorkbookExternalNameInput extends WorkbookExternalName { formulaOrRefString?: string }
export type WorkbookExternalLinksInput = Omit<WorkbookExternalLinks, 'links'> & {
  links: Array<Omit<WorkbookExternalLink, 'definedNames'> & { definedNames: WorkbookExternalNameInput[] }>
}
export interface WorkbookExternalSheet { sheetId: number; refreshError?: boolean; cells: WorkbookExternalCell[] }
export type WorkbookExternalCellType = 'n' | 'b' | 'e' | 's' | 'str' | 'd' | 'inlineStr'
export interface WorkbookExternalCell { row: number; col: number; kind: WorkbookExternalCellType; value?: string; metadataIndex?: number }
export const EXTERNAL_LINK_PATH_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath'
export const WORKBOOK_EXTERNAL_LINK_LIMIT = 1024
export const WORKBOOK_EXTERNAL_CACHE_CELLS = 1_000_000

export function workbookExternalLinkTarget(link: WorkbookExternalLink): string | undefined {
  return link.relationships.find(relation => relation.id === link.relationshipId && relation.kind.endsWith('/externalLinkPath'))?.target
}

/** Excel declares external workbook catalog indices as positive decimal numbers. */
export function workbookLinkQualifier(value: string | undefined): { slot: number; sheetName: string } | undefined {
  const match = value && /^\[([1-9]\d{0,6})\](.*)$/u.exec(value)
  return match ? { slot: Number(match[1]), sheetName: match[2]! } : undefined
}

export function normalizeWorkbookExternalLinks(input: unknown): WorkbookExternalLinks {
  const invalid = (): never => { throw new TypeError('工作簿外部链接数据无效或超出预算。') }
  const object = (value: unknown) => !value || typeof value !== 'object' || Array.isArray(value) ? invalid() : value as Record<string, unknown>
  const array = (value: unknown, limit: number) => !Array.isArray(value) || value.length > limit ? invalid() : value as unknown[]
  const integer = (value: unknown, end: number) => typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value >= end ? invalid() : value
  let textUnits = 0, cellCount = 0, columnCount = 0
  const text = (value: unknown, limit: number, empty = false) => {
    if (typeof value !== 'string' || value.length > limit || !empty && !value.length || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/u.test(value)) return invalid()
    textUnits += value.length
    if (textUnits > 64 * 1024 * 1024) return invalid()
    return value
  }
  const inputRecord = object(input), updateMode = inputRecord.updateMode
  if (updateMode !== undefined && updateMode !== 'userSet' && updateMode !== 'always' && updateMode !== 'never') return invalid()
  const links = array(inputRecord.links, WORKBOOK_EXTERNAL_LINK_LIMIT).map((value): WorkbookExternalLink => {
    const entry = object(value)
    const relationships = array(entry.relationships, 4096).map(value => {
      const relation = object(value)
      return { id: text(relation.id, 1024), kind: text(relation.kind, 4096), target: text(relation.target, 8192) }
    })
    if (new Set(relationships.map(relation => relation.id)).size !== relationships.length) return invalid()
    const relationshipId = entry.relationshipId === undefined ? undefined : text(entry.relationshipId, 1024)
    const opaqueXml = entry.opaqueXml === undefined ? undefined : text(entry.opaqueXml, 32 * 1024 * 1024)
    if (opaqueXml === undefined && relationshipId !== undefined && !relationships.some(relation => relation.id === relationshipId && relation.kind.endsWith('/externalLinkPath'))) return invalid()
    const sheetNames = array(entry.sheetNames, 65536).map(value => text(value, 255))
    if (new Set(sheetNames.map(name => name.toLowerCase())).size !== sheetNames.length) return invalid()
    const tables = entry.tables === undefined ? [] : array(entry.tables, 65536).map(value => {
      const table = object(value), sheetId = integer(table.sheetId, sheetNames.length)
      const startRow = integer(table.startRow, 1048576), endRow = integer(table.endRow, 1048576), startCol = integer(table.startCol, 16384)
      const columns = array(table.columns, 16384 - startCol).map(name => text(name, 1024))
      const { showHeaderRow, showTotalsRow } = table
      if (typeof showHeaderRow !== 'boolean' || typeof showTotalsRow !== 'boolean'
        || startRow > endRow || endRow + 1 - startRow < Number(showHeaderRow) + Number(showTotalsRow)
        || !columns.length || new Set(columns.map(name => name.toLowerCase())).size !== columns.length
        || (columnCount += columns.length) > WORKBOOK_EXTERNAL_CACHE_CELLS) return invalid()
      return { name: text(table.name, 1024), sheetId, startRow, endRow, startCol, columns, showHeaderRow, showTotalsRow }
    })
    if (tables.length && (opaqueXml !== undefined || new Set(tables.map(table => table.name.toLowerCase())).size !== tables.length)) return invalid()
    const definedNames = array(entry.definedNames, 65536).map(value => {
      const name = object(value)
      if (name.refersTo !== undefined && name.formulaOrRefString !== undefined && name.refersTo !== name.formulaOrRefString) return invalid()
      const expression = name.refersTo === undefined ? name.formulaOrRefString : name.refersTo
      return { name: text(name.name, 1024),
        ...(expression === undefined ? {} : { refersTo: text(expression, 262144, true) }),
        ...(name.sheetId === undefined ? {} : { sheetId: integer(name.sheetId, sheetNames.length) }) }
    })
    const sheets = array(entry.sheets, sheetNames.length).map(value => {
      const sheet = object(value), sheetId = integer(sheet.sheetId, sheetNames.length), seen = new Set<number>()
      if (sheet.refreshError !== undefined && typeof sheet.refreshError !== 'boolean') return invalid()
      const cells = array(sheet.cells, WORKBOOK_EXTERNAL_CACHE_CELLS - cellCount).map((value): WorkbookExternalCell => {
        const cell = object(value), row = integer(cell.row, 1_048_576), col = integer(cell.col, 16_384)
        const key = row * 16_384 + col, kind = cell.kind
        if (seen.has(key) || !['n', 'b', 'e', 's', 'str', 'd', 'inlineStr'].includes(kind as string)) return invalid()
        seen.add(key); cellCount++
        const scalar = cell.value === undefined ? undefined : text(cell.value, 262144, true)
        if (scalar && (kind === 'n' && (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(scalar.trim()) || !Number.isFinite(Number(scalar)))
          || kind === 'b' && !['0', '1', 'true', 'false'].includes(scalar.trim()))) return invalid()
        return { row, col, kind: kind as WorkbookExternalCellType,
          ...(scalar === undefined ? {} : { value: scalar }),
          ...(cell.metadataIndex === undefined ? {} : { metadataIndex: integer(cell.metadataIndex, 2 ** 32) }) }
      })
      return { sheetId, cells, ...(sheet.refreshError ? { refreshError: true } : {}) }
    })
    if (new Set(sheets.map(sheet => sheet.sheetId)).size !== sheets.length) return invalid()
    return { ...(relationshipId === undefined ? {} : { relationshipId }), ...(opaqueXml === undefined ? {} : { opaqueXml }),
      relationships, sheetNames, definedNames, sheets, ...(tables.length ? { tables } : {}) }
  })
  return { ...(updateMode === undefined ? {} : { updateMode }), links }
}
