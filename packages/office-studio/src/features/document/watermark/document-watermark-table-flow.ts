import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import type { DocumentTableSourceContinuation } from '../layout/document-block-continuation'
import type { DocumentLayout, LayoutLine } from '../layout/document-layout-types'
import { findDocumentBlock } from '../model/document-model'
import { documentBlockChildContainers } from '../model/document-structural-blocks'

/** A serialization of the existing source cursor, never a second pagination algorithm. */
export interface DocumentWatermarkTableContinuation {
  tableId: string
  row: number
  rowId: string
  consumedHeight?: number
  repeatHeader?: boolean
  complete: string[]
  paragraphs: Array<{ blockId: string; offset: number }>
  tables: DocumentWatermarkTableContinuation[]
}

export function documentWatermarkTableContinuation(tableId: string, cursor: DocumentTableSourceContinuation,
  depth = 0): DocumentWatermarkTableContinuation {
  if (depth > 32 || !Number.isInteger(cursor.row) || cursor.row < 0 || cursor.row >= 10_000 || !cursor.rowId
    || cursor.consumedHeight !== undefined && (!Number.isFinite(cursor.consumedHeight) || cursor.consumedHeight < 0)) {
    throw new RangeError('水印表格页流缺少有效的原始行游标。')
  }
  const complete = [...(cursor.content?.complete ?? [])], paragraphs = [...(cursor.content?.paragraphs ?? [])]
    .map(([blockId, value]) => ({ blockId, offset: value.offset })), tables = [...(cursor.content?.tables ?? [])]
    .map(([id, value]) => documentWatermarkTableContinuation(id, value, depth + 1))
  if (complete.length + paragraphs.length + tables.length > 100_000 || complete.some(id => !id || id.length > 4096)
    || paragraphs.some(item => !item.blockId || item.blockId.length > 4096 || !Number.isSafeInteger(item.offset) || item.offset < 0)) {
    throw new RangeError('水印表格页流超过来源地址预算。')
  }
  return { tableId, row: cursor.row, rowId: cursor.rowId, ...(cursor.consumedHeight === undefined ? {} : { consumedHeight: cursor.consumedHeight }),
    complete, paragraphs, tables }
}

function contains(block: DocumentBlock, id: string, depth = 0): boolean {
  if (depth > 64) throw new RangeError('水印表格来源超过64层。')
  return block.id === id || documentBlockChildContainers(block).some(children => children.some(child => contains(child, id, depth + 1)))
}

/** Only the first source fragment on a new physical page owns its native split.
 * Column continuations on the same page remain part of the ordinary table flow. */
export function documentWatermarkTableFlowForLine(model: DocumentModel, layout: DocumentLayout,
  line: { target: Pick<LayoutLine['target'], 'blockId' | 'cellBlockId'>; page: number; host?: LayoutLine['host'] }): DocumentWatermarkTableContinuation | undefined {
  const id = line.target.cellBlockId ?? line.target.blockId
  const fragments = [...(layout.tableFragments ?? []), ...(layout.auxiliaryContent ?? []).filter(content => content.host.kind === 'note')
    .flatMap(content => content.tableFragments)].filter(fragment => fragment.page === line.page && fragment.depth === 0 && !fragment.repeatedHeader
      && (!line.host && !fragment.host || line.host?.kind === 'note' && fragment.host?.kind === 'note'
        && line.host.noteKind === fragment.host.noteKind && line.host.noteId === fragment.host.noteId))
    .sort((left, right) => left.y - right.y || left.x - right.x)
  for (const fragment of fragments) {
    const block = findDocumentBlock(model, fragment.tableId)
    if (!block || block.type !== 'table' || !contains(block, id)) continue
    if (!fragment.continuedBefore || !fragment.sourceContinuation) return undefined
    const repeatHeader = [...(layout.tableFragments ?? []), ...(layout.auxiliaryContent ?? []).filter(content => content.host.kind === 'note')
      .flatMap(content => content.tableFragments)].some(header => header.page === fragment.page && header.tableId === fragment.tableId
        && header.depth === 0 && header.repeatedHeader && Math.abs(header.x - fragment.x) <= 1e-6 && header.y < fragment.y
        && (!line.host && !header.host || line.host?.kind === 'note' && header.host?.kind === 'note'
          && line.host.noteKind === header.host.noteKind && line.host.noteId === header.host.noteId))
    return { ...documentWatermarkTableContinuation(fragment.tableId, fragment.sourceContinuation), repeatHeader }
  }
  return undefined
}
