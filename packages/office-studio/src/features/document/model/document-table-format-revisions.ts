import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost } from './document-block-host'
import { isDocumentCellTextDirection, documentId, findDocumentBlock, tableForBlock, type DocumentTableCellStyle, type DocumentTableRow, type DocumentTableStyle } from './document-model'
import { documentTableGrid, documentTableWholeRange, type DocumentTableCellRange } from './document-table-grid'
import { documentTableRowProperties } from './document-table-style'
import type { DocumentRevisionActor } from './document-revisions'

export type DocumentTableFormatTarget = { tableId: string } & (
  | { scope?: 'table' }
  | { scope: 'grid' }
  | { scope: 'row'; rowId: string }
  | { scope: 'cell'; rowId: string; cellId: string }
)
export type DocumentTableRowFormat = Pick<DocumentTableRow, 'height' | 'heightRule' | 'allowSplit' | 'cellSpacing'> & { nativeProperties?: unknown }
export interface DocumentTableGridFormat extends Pick<DocumentTableStyle, 'preferredWidth' | 'nativeGridTwips'> { columnWidths?: number[]; width?: number }

interface DocumentTableFormatIdentity {
  id: string
  kind: 'formatting'
  author: string
  authorId?: string
  sourceAuthorId?: string
  date?: string
}
export type DocumentTableFormatSnapshot =
  | { scope?: 'table'; before: DocumentTableStyle }
  | { scope: 'grid'; before: DocumentTableGridFormat }
  | { scope: 'row'; rowId: string; before: DocumentTableRowFormat }
  | { scope: 'cell'; rowId: string; cellId: string; before: DocumentTableCellStyle }
export type DocumentTableFormatRevision = DocumentTableFormatIdentity & { tableId: string } & DocumentTableFormatSnapshot

function tableOwner(model: DocumentModel, tableId: string) {
  for (const { host, blocks } of [{ host: documentEditingBlockHost(model), blocks: model.blocks }, ...documentStoredBlockHosts(model)]) {
    const block = findDocumentBlock({ blocks }, tableId), table = block && tableForBlock(block)
    if (block && table) return { block, table, host }
  }
}

export const documentTableRevisionStyleFields = ['preferredWidth', 'align', 'indent', 'layout', 'cellMargin', 'cellSpacing', 'borders', 'fill', 'background',
  'positioning', 'offsetY', 'nativeProperties'] as const
const rowFields = ['height', 'heightRule', 'allowSplit', 'cellSpacing', 'nativeProperties'] as const
const cellFields = ['preferredWidth', 'textDirection', 'tcHideMark', 'tcFitText', 'noWrap', 'fill', 'background', 'verticalAlign', 'margin', 'marginSides', 'borders', 'nativeProperties'] as const
const gridFields = ['columnWidths', 'width', 'preferredWidth', 'nativeGridTwips'] as const

export function documentTableFormatKey(target: DocumentTableFormatTarget): string {
  return JSON.stringify([target.tableId, target.scope ?? 'table',
    'rowId' in target ? target.rowId : null, 'cellId' in target ? target.cellId : null])
}

export function validateDocumentTableFormatRevision(change: DocumentTableFormatRevision): void {
  if (!change?.id || change.kind !== 'formatting' || typeof change.tableId !== 'string' || !change.tableId || typeof change.author !== 'string'
    || !change.before || typeof change.before !== 'object' || Array.isArray(change.before)) throw new TypeError('表格属性修订无效。')
  let fields: readonly string[]
  switch (change.scope) {
    case undefined: case 'table': fields = documentTableRevisionStyleFields; break
    case 'grid': {
      const { columnWidths, width } = change.before
      if (columnWidths !== undefined && (!Array.isArray(columnWidths) || !columnWidths.length || columnWidths.length > 512
        || columnWidths.some(value => !Number.isFinite(value) || value <= 0))
        || width !== undefined && (!Number.isFinite(width) || width <= 0)) throw new TypeError('表格列宽修订无效。')
      const { nativeGridTwips } = change.before
      if (nativeGridTwips !== undefined && (!Array.isArray(nativeGridTwips) || nativeGridTwips.length !== columnWidths?.length
        || nativeGridTwips.some(value => value !== null && (!Number.isSafeInteger(value) || value < 0)))) throw new TypeError('表格原生列宽修订无效。')
      fields = gridFields
      break
    }
    case 'row': {
      const { height, heightRule, allowSplit } = change.before
      if (typeof change.rowId !== 'string' || !change.rowId || height !== undefined && (!Number.isFinite(height) || height <= 0)
        || heightRule !== undefined && !['auto', 'atLeast', 'exact'].includes(heightRule)
        || allowSplit !== undefined && typeof allowSplit !== 'boolean') throw new TypeError('表格行属性修订无效。')
      fields = rowFields
      break
    }
    case 'cell':
      if (typeof change.rowId !== 'string' || !change.rowId || typeof change.cellId !== 'string' || !change.cellId) throw new TypeError('表格单元格属性修订无效。')
      if (change.before.textDirection !== undefined && !isDocumentCellTextDirection(change.before.textDirection)) throw new TypeError('表格单元格文字方向修订无效。')
      for (const field of ['tcHideMark', 'tcFitText', 'noWrap'] as const) {
        if (change.before[field] !== undefined && typeof change.before[field] !== 'boolean') throw new TypeError('表格单元格开关修订无效。')
      }
      fields = cellFields
      break
    default: throw new TypeError('表格属性修订范围无效。')
  }
  if ('preferredWidth' in change.before) {
    const preferred = change.before.preferredWidth
    if (preferred !== undefined && (!preferred || !['auto', 'nil', 'dxa', 'pct'].includes(preferred.type)
      || (preferred.type === 'dxa' || preferred.type === 'pct') && (!Number.isFinite(preferred.value) || preferred.value < 0))) throw new TypeError('表格首选宽度修订无效。')
  }
  if ('cellSpacing' in change.before && change.before.cellSpacing !== undefined
    && (typeof change.before.cellSpacing !== 'number' || !Number.isFinite(change.before.cellSpacing) || change.before.cellSpacing < 0)) throw new TypeError('表格间距修订无效。')
  if (Object.keys(change.before).some(key => !fields.includes(key))) throw new TypeError('表格属性修订包含未知字段。')
}

export function documentTableFormatRevisionOwner(model: DocumentModel, target: DocumentTableFormatTarget) {
  const owner = tableOwner(model, target.tableId)
  if (!owner) return
  const grid = documentTableGrid(owner.table)
  const whole = documentTableWholeRange(grid)
  const rowIndex = 'rowId' in target ? owner.table.rows.findIndex(row => row.id === target.rowId) : undefined
  if (rowIndex !== undefined && rowIndex < 0) return
  const row = rowIndex === undefined ? undefined : owner.table.rows[rowIndex]
  const cell = target.scope === 'cell' ? grid.anchors.find(entry => entry.row === rowIndex && entry.cell.id === target.cellId) : undefined
  if (target.scope === 'cell' && !cell) return
  const range: DocumentTableCellRange = cell ? {
    startRow: cell.row, endRow: cell.row + cell.rowSpan - 1, startColumn: cell.column, endColumn: cell.column + cell.colSpan - 1,
  } : rowIndex === undefined ? whole : { ...whole, startRow: rowIndex, endRow: rowIndex }
  return { ...owner, row, rowIndex, cell: cell?.cell, grid, range }
}

function format(style: DocumentTableStyle | undefined): DocumentTableStyle {
  return Object.fromEntries(documentTableRevisionStyleFields.flatMap(key => style?.[key] === undefined ? [] : [[key, style[key]]]))
}

export function documentTableFormatSnapshot(style: DocumentTableStyle | undefined): DocumentTableStyle {
  return cloneModel(format(style))
}

export function documentTableCellFormatSnapshot(style: DocumentTableCellStyle): DocumentTableCellStyle {
  return cloneModel(cellFormat(style))
}

function cellFormat(style: DocumentTableCellStyle): DocumentTableCellStyle {
  return Object.fromEntries(cellFields.flatMap(key => style[key] === undefined ? [] : [[key, style[key]]]))
}

export function documentTableRowFormatSnapshot(table: NonNullable<ReturnType<typeof tableOwner>>['table'], index: number): DocumentTableRowFormat {
  const current = documentTableRowProperties(table, index), row = table.rows[index]!
  return { ...(current.height === undefined ? {} : { height: current.height }), heightRule: current.heightRule, allowSplit: current.allowSplit,
    ...(row.cellSpacing === undefined ? {} : { cellSpacing: row.cellSpacing }),
    ...(row.style?.nativeProperties === undefined ? {} : { nativeProperties: cloneModel(row.style.nativeProperties) }) }
}

export function applyDocumentTableFormat(style: DocumentTableStyle | undefined, previous: DocumentTableStyle): DocumentTableStyle {
  const next = { ...style }
  for (const key of documentTableRevisionStyleFields) delete next[key]
  const restored = { ...next, ...documentTableFormatSnapshot(previous) }
  if (previous.preferredWidth?.type === 'dxa' && previous.preferredWidth.value > 0) restored.width = previous.preferredWidth.value / 15
  else if (previous.preferredWidth || style?.preferredWidth) delete restored.width
  return restored
}

export function restoreDocumentTableFormat(owner: NonNullable<ReturnType<typeof documentTableFormatRevisionOwner>>, change: DocumentTableFormatRevision): void {
  const { table, row, rowIndex, cell } = owner
  switch (change.scope) {
    case 'grid': {
      const { columnWidths, width } = change.before
      if (columnWidths && columnWidths.length !== owner.grid.columnCount) throw new RangeError('表格列宽修订与当前网格不一致。')
      if (columnWidths) table.columnWidths = [...columnWidths]
      else delete table.columnWidths
      // The original authored CSS contract stores width with the grid.
      // For a native grid, tblW has its own independent tblPrChange owner.
      if (!change.before.preferredWidth && !table.style?.preferredWidth) {
        if (width !== undefined) table.style = { ...table.style, width }
        else if (table.style) delete table.style.width
      }
      if (change.before.nativeGridTwips) (table.style ??= {}).nativeGridTwips = [...change.before.nativeGridTwips]
      else if (table.style) delete table.style.nativeGridTwips
      break
    }
    case 'row': {
      const { nativeProperties, ...properties } = change.before
      const legacy = table.rowStyles?.[rowIndex!]
      if (legacy) for (const key of ['height', 'heightPx', 'heightTwips', 'heightRule', 'allowSplit', 'cantSplit']) delete legacy[key]
      for (const key of ['height', 'heightRule', 'allowSplit', 'cellSpacing'] as const) delete row![key]
      Object.assign(row!, properties)
      if (nativeProperties !== undefined) row!.style = { ...row!.style, nativeProperties: cloneModel(nativeProperties) }
      else if (row!.style) delete row!.style.nativeProperties
      break
    }
    case 'cell': {
      for (const key of cellFields) delete cell!.style[key]
      Object.assign(cell!.style, documentTableCellFormatSnapshot(change.before))
      break
    }
    default: table.style = applyDocumentTableFormat(table.style, change.before)
  }
  delete owner.block.metadata.html
}

export function reconcileTrackedDocumentTableFormats(before: DocumentModel, after: DocumentModel,
  pending: readonly DocumentTableFormatRevision[], tableIds: readonly string[], tracking: boolean, actor: DocumentRevisionActor, date: string): DocumentTableFormatRevision[] {
  const revisions = new Map(pending.map(change => [documentTableFormatKey(change), change]))
  for (const existing of pending) {
    const prior = documentTableFormatRevisionOwner(before, existing), current = documentTableFormatRevisionOwner(after, existing)
    if (!prior || !current || !sameDocumentBlockHost(prior.host, current.host)
      || existing.scope === 'grid' && prior.grid.columnCount !== current.grid.columnCount) throw new RangeError('待定表格属性修订的宿主已失效。')
  }
  if (!tracking) return [...revisions.values()]
  for (const tableId of new Set(tableIds)) {
    const prior = tableOwner(before, tableId), current = tableOwner(after, tableId)
    if (!prior || !current || current.host && current.host.kind !== DocHostKind.Story
      || !sameDocumentBlockHost(prior.host, current.host)) continue
    const identity = { kind: 'formatting' as const, tableId, author: actor.author || actor.userId, authorId: actor.userId, date }
    const record = (change: Omit<DocumentTableFormatIdentity, 'id'> & DocumentTableFormatTarget & { before: object }, updated: object) => {
      if (equivalentModelData(change.before, updated)) return
      const key = documentTableFormatKey(change), existing = revisions.get(key)
      if (existing) {
        if (equivalentModelData(existing.before, updated)) revisions.delete(key)
      } else revisions.set(key, { ...change, id: documentId('table-format'), before: cloneModel(change.before) } as DocumentTableFormatRevision)
    }
    record({ ...identity, before: format(prior.table.style) }, format(current.table.style))
    const gridFormat = (table: typeof prior.table): DocumentTableGridFormat => ({
      ...(table.columnWidths?.length ? { columnWidths: table.columnWidths } : {}),
      ...(table.style?.preferredWidth ? { preferredWidth: table.style.preferredWidth } : {}),
      ...(table.style?.nativeGridTwips ? { nativeGridTwips: table.style.nativeGridTwips } : {}),
      ...(table.style?.width === undefined ? {} : { width: table.style.width }),
    })
    if (documentTableGrid(prior.table).columnCount === documentTableGrid(current.table).columnCount) {
      const previousGrid = gridFormat(prior.table), updatedGrid = gridFormat(current.table)
      if (previousGrid.preferredWidth || updatedGrid.preferredWidth) {
        // Compare only column geometry when preferred width is separately tracked.
        delete previousGrid.preferredWidth
        delete updatedGrid.preferredWidth
        delete previousGrid.width
        delete updatedGrid.width
      }
      record({ ...identity, scope: 'grid', before: previousGrid }, updatedGrid)
    }
    const previousRows = new Map(prior.table.rows.map((row, index) => [row.id, { row, index }]))
    for (const [index, row] of current.table.rows.entries()) {
      const previous = previousRows.get(row.id)
      if (!previous) continue
      record({ ...identity, scope: 'row', rowId: row.id, before: documentTableRowFormatSnapshot(prior.table, previous.index) },
        documentTableRowFormatSnapshot(current.table, index))
      const previousCells = new Map(previous.row.cells.map(cell => [cell.id, cell]))
      for (const cell of row.cells) {
        const old = previousCells.get(cell.id)
        if (old) record({ ...identity, scope: 'cell', rowId: row.id, cellId: cell.id, before: cellFormat(old.style) }, cellFormat(cell.style))
      }
    }
  }
  return [...revisions.values()]
}
