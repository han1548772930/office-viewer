import { DocHostKind, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost,
  type DocumentAuxiliaryBlockHost } from './document-block-host'
import { documentBookmarkMetadata } from './document-bookmark-anchors'
import { createParagraph, documentId, findDocumentBlock, tableForBlock } from './document-model'
import { DOCUMENT_STORY_KEYS } from './document-story'
import { validateDocumentParagraphFormatRevision, type DocumentParagraphFormatRevision } from './document-paragraph-format-revisions'
import type { DocumentRevisionActor, DocumentRevisionState, DocumentTrackedRevision } from './document-revisions'
import { documentTableCellBlocks } from './document-table-continuations'
import { documentTableGrid } from './document-table-grid'
import { deleteDocumentTableRows } from './document-table-row-structure'
import { assertDocumentArchivedTableContent, documentArchivedTableParagraphs, documentTableRowRevisionBlocks,
  validateArchivedTableTextChildren, validateDocumentArchivedTableRow } from './document-table-row-revisions'
import { archiveTrackedDocumentTableRow, type DocumentTableRowEdit } from './document-tracked-table-rows'

export interface DocumentDeletedTableMark {
  id?: string
  rowId: string
  author: string
  authorId?: string
  sourceAuthorId?: string
  date?: string
}

export interface DocumentDeletedTableRevision {
  id: string
  kind: 'deletion'
  block: DocumentBlock
  beforeBlockId?: string
  afterBlockId?: string
  host?: Extract<DocumentAuxiliaryBlockHost, { kind: 'story' }>
  rows: DocumentDeletedTableMark[]
  changes?: DocumentTrackedRevision[]
  paragraphFormats?: DocumentParagraphFormatRevision[]
}

export function documentDeletedTableParagraphs(block: DocumentBlock): DocumentBlock[] {
  const blocks = tableForBlock(block)?.rows.flatMap(row => row.cells.flatMap(documentTableCellBlocks)) ?? []
  return documentArchivedTableParagraphs(blocks)
}

export function documentDeletedTableRowMarkId(table: DocumentDeletedTableRevision, row: DocumentDeletedTableMark): string {
  return row.id ?? table.id + '/row/' + row.rowId
}

export function documentDeletedTableArchive(block: DocumentBlock, blocks: DocumentBlock[],
  host: DocumentDeletedTableRevision['host'], id: string, rows: DocumentDeletedTableMark[],
  state?: DocumentRevisionState): DocumentDeletedTableRevision {
  const at = blocks.indexOf(block)
  if (at < 0) throw new RangeError('待删表格缺少正文位置。')
  const ids = new Set(documentDeletedTableParagraphs(block).map(paragraph => paragraph.id))
  const changes = state?.changes.filter(change => ids.has(change.blockId))
  const formats = state?.paragraphFormats?.filter(change => ids.has(change.blockId))
  return { id, kind: 'deletion', block: cloneModel(block), rows,
    beforeBlockId: blocks[at + 1]?.id, afterBlockId: blocks[at - 1]?.id,
    ...(host ? { host } : {}), ...(changes?.length ? { changes } : {}), ...(formats?.length ? { paragraphFormats: formats } : {}) }
}

export function documentDeletedTableLocation(model: DocumentModel, table: DocumentDeletedTableRevision) {
  const editing = documentEditingBlockHost(model)
  const scope = sameDocumentBlockHost(editing, table.host) ? { blocks: model.blocks, host: editing }
    : documentStoredBlockHosts(model).find(entry => sameDocumentBlockHost(entry.host, table.host))
  if (!scope || findDocumentBlock({ blocks: scope.blocks }, table.block.id)) throw new RangeError('待删表格的内容区已改变。')
  const before = scope.blocks.findIndex(block => block.id === table.beforeBlockId)
  const after = scope.blocks.findIndex(block => block.id === table.afterBlockId)
  if (before >= 0 && after >= before) throw new RangeError('待删表格的两个相邻块顺序已改变。')
  if (before >= 0) return { ...scope, at: before }
  if (after >= 0) return { ...scope, at: after + 1 }
  if (table.beforeBlockId !== undefined || table.afterBlockId !== undefined) throw new RangeError('请先处理待删表格，再移除其相邻正文。')
  return { ...scope, at: 0 }
}

export function validateDocumentDeletedTableRevision(change: DocumentDeletedTableRevision): void {
  const table = change.block && tableForBlock(change.block)
  if (!change?.id || change.kind !== DocRevisionKind.Deletion || !table || !Array.isArray(change.rows) || !change.rows.length
    || change.host && (change.host.kind !== DocHostKind.Story || typeof change.host.sectionId !== 'string' || !change.host.sectionId
      || !DOCUMENT_STORY_KEYS.includes(change.host.story))
    || [change.beforeBlockId, change.afterBlockId].some(id => id !== undefined && (typeof id !== 'string' || !id || id === change.block.id))
    || change.beforeBlockId && change.afterBlockId === change.beforeBlockId
    || change.rows.length !== table.rows.length || change.rows.some((mark, index) => !mark || mark.rowId !== table.rows[index]?.id
      || typeof mark.author !== 'string' || new TextEncoder().encode(mark.author).length > 1024 || /\p{Cc}/u.test(mark.author)
      || mark.sourceAuthorId !== undefined && (typeof mark.sourceAuthorId !== 'string' || !mark.sourceAuthorId.trim()
        || new TextEncoder().encode(mark.sourceAuthorId).length > 1024 || /\p{Cc}/u.test(mark.sourceAuthorId))
      || mark.date !== undefined && (typeof mark.date !== 'string' || new TextEncoder().encode(mark.date).length > 64 || /\p{Cc}/u.test(mark.date)))
    || change.changes !== undefined && !Array.isArray(change.changes)
    || change.paragraphFormats !== undefined && !Array.isArray(change.paragraphFormats)) throw new TypeError('整表删除修订的身份或结构无效。')
  documentTableGrid(table)
  assertDocumentArchivedTableContent([change.block], true)
  const paragraphs = documentDeletedTableParagraphs(change.block)
  const blocks = new Map(paragraphs.map(block => [block.id, block]))
  if (blocks.size !== paragraphs.length) throw new RangeError('整表归档缺少可独立恢复的段落。')
  const nested = new Map<string, DocumentTrackedRevision[]>(), ids = new Set([change.id])
  for (const row of change.rows) {
    const id = documentDeletedTableRowMarkId(change, row)
    if (typeof id !== 'string' || !id || ids.has(id)) throw new RangeError('整表归档中的行修订身份重复或缺失。')
    ids.add(id)
  }
  for (const child of change.changes ?? []) {
    if (!blocks.has(child.blockId) || ids.has(child.id)) throw new RangeError('整表归档中的文字修订缺少独立身份。')
    ids.add(child.id)
    const list = nested.get(child.blockId) ?? []
    list.push(child); nested.set(child.blockId, list)
  }
  for (const [id, children] of nested) {
    validateArchivedTableTextChildren({ id: change.id, kind: 'deletion', block: blocks.get(id)!,
      beforeBlockId: '', author: '', children })
  }
  const formatOwners = new Set<string>()
  for (const format of change.paragraphFormats ?? []) {
    validateDocumentParagraphFormatRevision(format)
    if (!blocks.has(format.blockId) || formatOwners.has(format.blockId) || ids.has(format.id)) throw new RangeError('整表归档中的段落格式修订缺少独立身份。')
    ids.add(format.id); formatOwners.add(format.blockId)
  }
}

/** Accept one physical deletion or restore that row and retain the other
 * native marks through the normal active table review model. */
export function decideDeletedTableRow(change: DocumentDeletedTableRevision, index: number, decision: 'accept' | 'reject') {
  const row = change.rows[index]
  if (!row) throw new RangeError('整表归档的所选行不存在。')
  const owned = new Set(documentArchivedTableParagraphs(documentTableRowRevisionBlocks(change.block, index)).map(block => block.id))
  const split = <T extends { blockId: string }>(items: readonly T[]) => {
    const retained: T[] = [], selected: T[] = []
    for (const item of items) (owned.has(item.blockId) ? selected : retained).push(item)
    return { retained, selected }
  }
  const text = split(change.changes ?? []), formats = split(change.paragraphFormats ?? [])
  const block = cloneModel(change.block), table = tableForBlock(block)!
  const deleted = [...text.selected, ...formats.selected].map(item => item.id)
  if (decision === 'accept') {
    if (table.rows.length === 1) return { deleted }
    deleteDocumentTableRows(table, documentTableGrid(table), index, index)
    delete block.metadata.html
    const remaining = { ...change, block, rows: change.rows.filter((_, at) => at !== index),
      changes: text.retained.length ? text.retained : undefined, paragraphFormats: formats.retained.length ? formats.retained : undefined }
    validateDocumentDeletedTableRevision(remaining)
    return { remaining, deleted }
  }
  if (index + 1 < table.rows.length) deleteDocumentTableRows(table, documentTableGrid(table), index + 1, table.rows.length - 1)
  if (index > 0) deleteDocumentTableRows(table, documentTableGrid(table), 0, index - 1)
  delete block.metadata.html
  const grid = documentTableGrid(tableForBlock(change.block)!), live = new Set(documentTableGrid(table).anchors.map(owner => owner.cell.id))
  const pending = change.rows.flatMap((mark, at) => {
    if (at === index) return []
    const archived = archiveTrackedDocumentTableRow(grid, at, { ...mark, id: documentDeletedTableRowMarkId(change, mark), tableId: block.id },
      at < index ? row.rowId : null, live, { changes: text.retained, paragraphFormats: formats.retained })
    validateDocumentArchivedTableRow(table, at < index ? 0 : 1, archived)
    return [archived]
  })
  return { restored: { ...change, block }, pending, changes: text.selected, formats: formats.selected }
}

// ONLYOFFICE word SDK 99dbe255, document content Delete Table delegates to
// tracked removal of each selected physical row in Table.$D.
export function captureTrackedDocumentDeletedTables(before: DocumentModel, after: DocumentModel, state: DocumentRevisionState,
  edits: readonly DocumentTableRowEdit[], actor: DocumentRevisionActor, date: string): DocumentDeletedTableRevision[] {
  const retained = [...state.tableDeletions ?? []]
  const ownership = [{ blocks: before.blocks, host: documentEditingBlockHost(before) }, ...documentStoredBlockHosts(before)]
  for (const edit of edits) {
    if (edit.kind !== DocRevisionKind.Deletion) continue
    const owner = ownership.find(entry => entry.blocks.some(block => block.id === edit.tableId))
    const block = owner?.blocks.find(block => block.id === edit.tableId)
    const table = block && tableForBlock(block)
    if (!owner || !block || !table || owner.host && owner.host.kind !== DocHostKind.Story
      || !equivalentModelData(table.rows.map(row => row.id), edit.rowIds)) continue
    const following = sameDocumentBlockHost(documentEditingBlockHost(after), owner.host) ? after.blocks
      : documentStoredBlockHosts(after).find(entry => sameDocumentBlockHost(entry.host, owner.host))?.blocks
    if (!following || findDocumentBlock({ blocks: following }, edit.tableId)) continue
    if (state.tableRows?.some(change => change.tableId === block.id) || state.tableFormats?.some(change => change.tableId === block.id)) {
      throw new RangeError('请先处理此表格已有的行或表格属性修订。')
    }
    const ids = new Set([block.id, ...documentDeletedTableParagraphs(block).map(paragraph => paragraph.id)])
    if (state.unresolved.some(change => change.blockIds.some(id => ids.has(id)))
      || before.contentControls?.some(control => ids.has(control.blockId) || control.tableRowRange?.tableId === block.id
        || control.blockRange?.blockIds.some(id => ids.has(id)))
      || documentBookmarkMetadata(before.metadata).some(bookmark => ids.has(bookmark.start.blockId) || ids.has(bookmark.end.blockId))
      || Object.values(before.comments ?? {}).some(comment => comment.anchor.some(anchor => ids.has(anchor.blockId)))) {
      throw new RangeError('归档整表前需要保留其控件、批注或未解析修订。')
    }
    const rows = table.rows.map(row => ({ rowId: row.id, author: actor.author || actor.userId, authorId: actor.userId, date }))
    const record = documentDeletedTableArchive(block, owner.blocks, owner.host, documentId('table-deletion'), rows, state)
    if (!record.beforeBlockId && !record.afterBlockId) record.beforeBlockId = following[0]?.id
    validateDocumentDeletedTableRevision(record)
    const successor = retained.findIndex(change => sameDocumentBlockHost(change.host, record.host) && change.afterBlockId === block.id)
    for (const [index, change] of retained.entries()) {
      if (!sameDocumentBlockHost(change.host, record.host)) continue
      if (change.beforeBlockId === block.id) retained[index] = {
        ...change, beforeBlockId: record.beforeBlockId, afterBlockId: change.afterBlockId ?? record.afterBlockId,
      }
      else if (change.afterBlockId === block.id) retained[index] = {
        ...change, afterBlockId: record.afterBlockId, beforeBlockId: change.beforeBlockId ?? record.beforeBlockId,
      }
    }
    retained.splice(successor >= 0 ? successor : retained.length, 0, record)
  }
  for (const change of retained) documentDeletedTableLocation(after, change)
  return retained
}

/** Keep a real paragraph when the imported table was the story's only block. */
export function removeImportedDeletedTable(blocks: DocumentBlock[], block: DocumentBlock): void {
  const at = blocks.indexOf(block)
  if (at < 0) throw new RangeError('原生待删表格的位置无效。')
  blocks.splice(at, 1)
  if (!blocks.length) blocks.push(createParagraph())
}
