import { DocHostKind } from '../domain/document-kinds'
import type { DocumentModel } from '../domain/model'
import { equivalentModelData } from '../platform/commands/model-equivalence'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { tableForBlock } from '../features/document/model/document-model'
import { resolveDocumentTableGridWidths } from '../features/document/model/document-table-style'
import { documentTableGrid } from '../features/document/model/document-table-grid'
import { documentTableCellFormatSnapshot, documentTableFormatSnapshot, type DocumentTableFormatRevision, type DocumentTableFormatSnapshot } from '../features/document/model/document-table-format-revisions'
import { documentRevisionTableBlocks } from '../features/document/model/document-table-row-revisions'
import { normalizePreviousTableCellProperties, normalizePreviousTableProperties, normalizePreviousTableRowProperties } from './documentTables'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const array = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const text = (value: unknown): string | undefined => typeof value === 'string' ? value : undefined
const ownerKey = (ref: Record<string, unknown>) => JSON.stringify([ref.partName, ref.story, ref.nodeId])
const scopesByOwner = ['table', 'table_grid', 'table_row', 'table_cell']
type ImportProof = { change: DocumentTableFormatRevision; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[]; sourceRow?: number; sourceCell?: number }

export function importedDocumentTableFormats(model: DocumentModel, revisions: readonly unknown[]) {
  const candidates = new Map<string, unknown[]>()
  for (const native of revisions) {
    const revision = record(native), refs = array(revision.sourceRefs), ref = record(refs[0])
    if (revision.kind !== 'formatting' || !scopesByOwner.includes(String(revision.scope)) || !text(ref.nodeId)
      || revision.scope !== 'table_row' && refs.length !== 1
      || refs.some(item => {
        const source = record(item)
        return source.offsetEncoding !== 'utf-16' || source.partName !== ref.partName || source.story !== ref.story || source.start != null || source.end != null
      })) continue
    const key = ownerKey(ref), previous = candidates.get(key) ?? []
    previous.push(native); candidates.set(key, previous)
  }
  const result = new Map<unknown, ImportProof>()
  const scopes = [{ blocks: model.blocks, host: undefined }, ...documentStoredBlockHosts(model).filter(entry => entry.host.kind === DocHostKind.Story)]
  for (const { blocks, host } of scopes) for (const block of documentRevisionTableBlocks(blocks)) {
    const table = tableForBlock(block)
    const refs = array(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs)
    const data = record(record(record(block.metadata.source).details).nativeTableProperties)
    if (!table) continue
    const register = (value: unknown, scope: string, relative: string[], from: (prior: unknown) => DocumentTableFormatSnapshot,
      sourceRow?: number, sourceCell?: number) => {
      const proof = record(value)
      if (proof.version !== 1) return
      const matches = refs.flatMap(owner => {
        const ref = record(owner)
        if (!text(ref.nodeId)) return []
        const nodeId = String(ref.nodeId) + (relative[0] ?? '')
        return (candidates.get(ownerKey({ ...ref, nodeId })) ?? []).filter(native => {
          const revision = record(native), sources = array(revision.sourceRefs)
          return revision.scope === scope && sources.length === Math.max(relative.length, 1)
            && sources.every((source, index) => record(source).nodeId === String(ref.nodeId) + (relative[index] ?? ''))
        })
      })
      const native = matches[0], revision = record(native), id = text(revision.id)
      if (matches.length !== 1 || !id || result.has(native) || proof.sourceId !== revision.sourceId || text(proof.author) !== text(revision.author)
        || text(proof.date) !== text(revision.date) || !equivalentModelData(proof.properties, revision.properties)) return
      const snapshots = from(proof.prior)
      const sourceAuthorId = text(proof.sourceAuthorId), date = text(revision.date)
      result.set(native, { host, ownerRefs: refs, ...(sourceRow === undefined ? {} : { sourceRow }), ...(sourceCell === undefined ? {} : { sourceCell }),
        change: { ...snapshots, id, tableId: block.id, kind: 'formatting', author: text(revision.author) ?? '',
          ...(date === undefined ? {} : { date }), ...(sourceAuthorId === undefined ? {} : { sourceAuthorId }) } })
    }
    register(data.formatRevision, 'table', [], prior => ({ before: documentTableFormatSnapshot(normalizePreviousTableProperties(prior, table)) }))
    if (data.gridFormatRevision === undefined && data.rows === undefined) continue
    const grid = documentTableGrid(table)
    const gridSource = record(record(data.gridFormatRevision).prior), nativeWidths = array(gridSource.columnWidthsTwips)
    if (nativeWidths.length === grid.columnCount && nativeWidths.every(width => width === null
      || typeof width === 'number' && Number.isSafeInteger(width) && width >= 0 && width <= 2147483647)) {
      const source = nativeWidths as (number | null)[]
      const sparse = source.some(width => !width)
      const preferredWidth = table.style?.preferredWidth
      const columnWidths = sparse ? resolveDocumentTableGridWidths({ ...grid,
        table: { ...table, style: { ...table.style, nativeGridTwips: source } },
      }, table.style?.width ?? 600) : source.map(width => Number(width) / 15)
      // tblGridChange owns column geometry only. Preserve the current tblW
      // measurement kind when the old grid is accepted as a rejection target.
      register(data.gridFormatRevision, 'table_grid', [], () => ({ scope: 'grid', before: {
        columnWidths,
        ...(sparse ? { nativeGridTwips: [...source] } : {}),
        ...(preferredWidth ? { preferredWidth: { ...preferredWidth }, ...(table.style?.width != null ? { width: table.style.width } : {}) }
          : { width: columnWidths.reduce((sum, width) => sum + width, 0) }),
      } }))
    }
    const anchors = new Map(grid.anchors.map(owner => [owner.row + ':' + owner.column, owner]))
    for (const [rowIndex, item] of array(data.rows).entries()) {
      const row = table.rows[rowIndex], source = record(item), cells = array(source.cells)
      if (!row || !cells.length) continue
      const prefix = '/row/' + rowIndex + '/cell/'
      register(source.formatRevision, 'table_row', cells.map((_cell, index) => prefix + index), prior => {
        const before = normalizePreviousTableRowProperties(prior, rowIndex < (table.headerRowCount ?? 0))
        const { heightRule } = before
        if (heightRule !== 'auto' && heightRule !== 'exact' && heightRule !== 'atLeast') throw new TypeError('修订的文档表格行高规则无效')
        return { scope: 'row', rowId: row.id, before: { ...before, heightRule } }
      }, rowIndex)
      for (const [cellIndex, item] of cells.entries()) {
        const source = record(item), owner = anchors.get(rowIndex + ':' + source.columnIndex)
        if (!owner || source.sourceCell !== cellIndex) continue
        register(source.formatRevision, 'table_cell', [prefix + cellIndex], prior => ({ scope: 'cell', rowId: row.id, cellId: owner.cell.id,
          before: documentTableCellFormatSnapshot(normalizePreviousTableCellProperties(prior, table, owner)) }), rowIndex, cellIndex)
      }
    }
  }
  return result
}
