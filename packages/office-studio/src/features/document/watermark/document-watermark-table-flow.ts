import { DocBlockType, DocHostKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import type { DocumentTableSourceContinuation } from '../layout/document-block-continuation'
import type { DocumentLayout, LayoutLine, LayoutTableFragment } from '../layout/document-layout-types'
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

function sameFlowHost(left: LayoutLine['host'], right: LayoutLine['host']): boolean {
  return !left && !right || left?.kind === DocHostKind.Note && right?.kind === DocHostKind.Note
    && left.noteKind === right.noteKind && left.noteId === right.noteId
}

function tableFragmentsForPage(layout: DocumentLayout, page: number, host?: LayoutLine['host']): LayoutTableFragment[] {
  return [...(layout.tableFragments ?? []), ...(layout.auxiliaryContent ?? []).filter(content => content.host.kind === DocHostKind.Note)
    .flatMap(content => content.tableFragments)].filter(fragment => fragment.page === page && fragment.depth === 0
      && sameFlowHost(host, fragment.host)).sort((left, right) => left.y - right.y || left.x - right.x)
}

function continuationForFragment(fragment: LayoutTableFragment, fragments: readonly LayoutTableFragment[]): DocumentWatermarkTableContinuation | undefined {
  if (!fragment.continuedBefore || !fragment.sourceContinuation) return undefined
  const repeatHeader = fragments.some(header => header.tableId === fragment.tableId && header.repeatedHeader
    && Math.abs(header.x - fragment.x) <= 1e-6 && header.y < fragment.y)
  return { ...documentWatermarkTableContinuation(fragment.tableId, fragment.sourceContinuation), repeatHeader }
}

export interface DocumentWatermarkTablePageContinuation {
  tableContinuation: DocumentWatermarkTableContinuation
  /** The published row fragment position in physical-page CSS pixels. */
  lineTop: number
}

/** An exact/minimum-height row may continue with no new text line. Retain its
 * actual row cursor and consumed height so native IO can project that page
 * without inventing a paragraph/PAGEREF position. The caller supplies the
 * scoped body/note model just as it does for line-based table continuations. */
export function documentWatermarkTablePageContinuations(model: DocumentModel, layout: DocumentLayout, pageIndex: number,
  host?: LayoutLine['host']): DocumentWatermarkTablePageContinuation[] {
  const page = layout.pages[pageIndex]
  if (!page) throw new RangeError('水印表格续页的物理页面已不存在。')
  const fragments = tableFragmentsForPage(layout, pageIndex, host), seen = new Set<string>()
  const result: DocumentWatermarkTablePageContinuation[] = []
  for (const fragment of fragments) {
    if (fragment.repeatedHeader || seen.has(fragment.tableId)) continue
    seen.add(fragment.tableId)
    const table = findDocumentBlock(model, fragment.tableId)
    if (!table || table.type !== DocBlockType.Table) throw new RangeError('水印表格续页的源表格已不存在。')
    const tableContinuation = continuationForFragment(fragment, fragments)
    if (!tableContinuation) continue
    const lineTop = fragment.y - page.y
    if (!Number.isFinite(lineTop)) throw new RangeError('水印表格续页的来源位置无效。')
    result.push({ tableContinuation, lineTop })
  }
  return result
}

/** Only the first source fragment on a new physical page owns its native split.
 * Column continuations on the same page remain part of the ordinary table flow. */
export function documentWatermarkTableFlowForLine(model: DocumentModel, layout: DocumentLayout,
  line: { target: Pick<LayoutLine['target'], 'blockId' | 'cellBlockId'>; page: number; host?: LayoutLine['host'] }): DocumentWatermarkTableContinuation | undefined {
  const id = line.target.cellBlockId ?? line.target.blockId
  const fragments = tableFragmentsForPage(layout, line.page, line.host)
  for (const fragment of fragments) {
    if (fragment.repeatedHeader) continue
    const block = findDocumentBlock(model, fragment.tableId)
    if (!block || block.type !== DocBlockType.Table || !contains(block, id)) continue
    return continuationForFragment(fragment, fragments)
  }
  return undefined
}
