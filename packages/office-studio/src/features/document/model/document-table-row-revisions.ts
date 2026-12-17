import { DocBlockType, DocDrawingKind, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { documentImageAtom } from '../images/document-image-atom'
import { normalizeDocumentImage } from '../images/document-image-model'
import { cloneModel } from '../../../domain/serialization'
import { documentEditingBlockHost, documentStoredBlockHosts } from './document-block-host'
import { createParagraph, findDocumentBlock, tableForBlock, type DocumentCell, type DocumentTable, type DocumentTableContinuationContent, type DocumentTableRow } from './document-model'
import { supportedRevisionParagraph, validateArchivedTextRanges, type DocumentDeletedParagraphRevision } from './document-paragraph-revisions'
import { validateDocumentParagraphFormatRevision, type DocumentParagraphFormatRevision } from './document-paragraph-format-revisions'
import type { DocumentDeletedTableRevision } from './document-deleted-tables'
import type { DocumentTrackedRevision } from './document-revisions'
import { documentBlockChildContainers, visitDocumentBlocks } from './document-structural-blocks'
import { documentTableGrid, type DocumentTableGrid } from './document-table-grid'
import { documentTableCellBlocks, documentTableContinuationEntries } from './document-table-continuations'
import { rebuildDocumentTableRows } from './document-table-row-structure'
import { documentTextFieldRanges } from './document-text-fields'

export interface DocumentTableRowRevisionAuthor {
  id: string
  tableId: string
  rowId: string
  author: string
  authorId?: string
  sourceAuthorId?: string
  date?: string
}

export type DocumentTableRowRevision = DocumentTableRowRevisionAuthor & (
  | { kind: 'insertion' }
  | { kind: 'deletion'; row: DocumentTableRow; beforeRowId: string | null; header: boolean; rowStyle?: Record<string, unknown>;
      continuations?: DocumentTableArchivedContinuation[]; mergeRestarts?: string[]; children?: DocumentTrackedRevision[];
      paragraphFormats?: DocumentParagraphFormatRevision[] }
)
export type DocumentDeletedTableRowRevision = Extract<DocumentTableRowRevision, { kind: 'deletion' }>
export interface DocumentTableArchivedContinuation {
  ownerCellId: string
  column: number
  colSpan: number
  content?: DocumentTableContinuationContent
  nativeProperties?: Record<string, unknown>
  /** The same tracked deletion removed the merge's complete live extent. */
  detached?: boolean
}

export function documentTableRowRevisionOwner(model: DocumentModel, change: DocumentTableRowRevision) {
  const owners = [{ host: documentEditingBlockHost(model), blocks: model.blocks }, ...documentStoredBlockHosts(model)]
  for (const { host, blocks } of owners) {
    const block = findDocumentBlock({ blocks }, change.tableId), table = block && tableForBlock(block)
    if (!block || !table) continue
    const anchor = change.kind === DocRevisionKind.Deletion ? change.beforeRowId : change.rowId
    const row = anchor === null ? table.rows.length : table.rows.findIndex(row => row.id === anchor)
    if (row >= 0) return { block, table, row, host }
  }
}

export function documentArchivedTableRowBlocks(change: DocumentDeletedTableRowRevision): DocumentBlock[] {
  return [...change.row.cells.flatMap(cell => documentTableCellBlocks(cell)), ...change.continuations?.flatMap(entry => entry.content?.blocks ?? []) ?? []]
}

export function documentArchivedTableParagraphs(blocks: readonly DocumentBlock[]): DocumentBlock[] {
  const result: DocumentBlock[] = []
  visitDocumentBlocks(blocks, block => {
    if (block.type !== DocBlockType.Table) result.push(block)
  })
  return result
}

export function assertDocumentArchivedTableContent(blocks: DocumentBlock[], allowPictures = false): void {
  const pictures = new Set<string>(), owners = new Set<string>()
  const positions: number[] = []
  let paragraphStart = 0
  visitDocumentBlocks(blocks, block => {
    const table = tableForBlock(block)
    if (table) { documentTableGrid(table); return }
    const { documentTextFields: _fields, ...metadata } = block.metadata
    let offset = paragraphStart
    const runs = allowPictures ? block.runs.filter(run => {
      const start = offset
      offset += run.text.length
      const atom = documentImageAtom(run)
      if (!atom) return true
      const { imageAtom: _image, ...rest } = run.metadata ?? {}
      if (!run.id || atom.runId !== run.id || !atom.imageId.trim() || pictures.has(atom.imageId) || owners.has(run.id)
        || !/^data:image\/(?:png|jpe?g|gif|bmp);base64,[A-Za-z0-9+/]+={0,2}$/iu.test(atom.image.src)
        || rest.officeEmbeddedDocInline || rest.officeNativeEmbeddedSource
        || !supportedRevisionParagraph({ ...block, metadata, runs: [{ ...run, text: '', metadata: rest }] })) {
        throw new RangeError('归档图片缺少独立的嵌入资源或文字锚点。')
      }
      // Both inline and floating images own a single anchored run. The shared
      // normalizer validates the five supported styles, positions and extents.
      normalizeDocumentImage(atom.image)
      pictures.add(atom.imageId); owners.add(run.id)
      positions.push(start)
      return false
    }) : block.runs
    paragraphStart = offset + 1
    if (!supportedRevisionParagraph({ ...block, metadata, runs })) {
      throw new RangeError('归档表格包含无法单独恢复的内容。')
    }
  })
  // Same half-open UTF-16 coordinates and paragraph separators as documentTextFieldRanges.
  for (const range of documentTextFieldRanges({ blocks })) {
    let low = 0, high = positions.length
    while (low < high) {
      const mid = (low + high) >>> 1
      if (positions[mid]! < range.absoluteStart) low = mid + 1
      else high = mid
    }
    if (low < positions.length && positions[low]! < range.absoluteEnd) {
      throw new RangeError('归档图片不能位于字段结果内。')
    }
  }
}

/** Archived images are absent from live drawing indexes until rejection. */
export function assertArchivedRowPictureOwners(model: DocumentModel, rows: readonly DocumentTableRowRevision[],
  tables: readonly DocumentDeletedTableRevision[] = []): void {
  const ids = new Set<string>(), runs = new Set<string>()
  function collect(blocks: DocumentBlock[]) {
    visitDocumentBlocks(blocks, block => {
      for (const run of block.runs) {
        const atom = documentImageAtom(run)
        if (!atom) continue
        if (ids.has(atom.imageId) || runs.has(run.id)) throw new RangeError('表格修订重复持有图片。')
        ids.add(atom.imageId); runs.add(run.id)
      }
    })
  }
  for (const row of rows) if (row.kind === DocRevisionKind.Deletion) collect(documentArchivedTableRowBlocks(row))
  for (const table of tables) collect([table.block])
  if (!ids.size) return
  for (const blocks of [model.blocks, ...Array.from(documentStoredBlockHosts(model), owner => owner.blocks)]) {
    visitDocumentBlocks(blocks, block => {
      if (block.type === DocBlockType.Image && ids.has(block.id) || block.runs.some(run => runs.has(run.id) || ids.has(documentImageAtom(run)?.imageId ?? ''))) {
        throw new RangeError('归档图片与当前正文对象冲突。')
      }
    })
  }
  if (model.drawingState?.groups?.some(group => group.members.some(item => item.kind === DocDrawingKind.Image && ids.has(item.id)))) {
    throw new RangeError('请先解除行内图片的绘图组合。')
  }
}

function assertArchivedRevisionHost(block: DocumentBlock): void {
  if (supportedRevisionParagraph(block)) return
  // Fields have their own source offsets and cannot be rebased as plain text.
  if (block.metadata.documentTextFields) throw new TypeError('归档文字修订不能与字段共用段落。')
  assertDocumentArchivedTableContent([block], true)
}

export function validateArchivedTableTextChildren(revision: DocumentDeletedParagraphRevision): void {
  assertArchivedRevisionHost(revision.block)
  validateArchivedTextRanges(revision)
}

export function validateDocumentArchivedTableRevisions(change: DocumentDeletedTableRowRevision, ids?: Set<string>,
  activeText?: ReadonlySet<string>, activeFormats?: ReadonlySet<string>): void {
  if (change.children === undefined && change.paragraphFormats === undefined) return
  if (change.children !== undefined && !Array.isArray(change.children)
    || change.paragraphFormats !== undefined && !Array.isArray(change.paragraphFormats)) throw new TypeError('归档表格行的修订无效。')
  const blocks = new Map(documentArchivedTableParagraphs(documentArchivedTableRowBlocks(change)).map(block => [block.id, block]))
  const grouped = new Map<string, DocumentTrackedRevision[]>()
  const owned = new Set<string>()
  for (const child of change.children ?? []) {
    if (!child?.id || child.id === change.id || owned.has(child.id) || ids?.has(child.id) || activeText?.has(child.blockId)) {
      throw new TypeError('归档行内文字修订身份重复或属于当前段落。')
    }
    owned.add(child.id)
    ids?.add(child.id)
    const items = grouped.get(child.blockId) ?? []
    items.push(child)
    grouped.set(child.blockId, items)
  }
  for (const [id, children] of grouped) {
    const block = blocks.get(id)
    if (!block) throw new RangeError('归档行内文字修订缺少真实段落。')
    validateArchivedTableTextChildren({ ...change, block, children, beforeBlockId: '' })
  }
  const formatted = new Set<string>()
  for (const format of change.paragraphFormats ?? []) {
    validateDocumentParagraphFormatRevision(format)
    const block = blocks.get(format.blockId)
    if (format.id === change.id || owned.has(format.id) || ids?.has(format.id)
      || formatted.has(format.blockId) || activeFormats?.has(format.blockId) || !block) {
      throw new TypeError('归档表格行的段落格式修订身份或宿主无效。')
    }
    assertArchivedRevisionHost(block)
    formatted.add(format.blockId); owned.add(format.id); ids?.add(format.id)
  }
}

/** A deleted row contributes no active cells until restored in its retained slot. */
export function validateDocumentArchivedTableRow(table: DocumentTable, at: number, change: DocumentDeletedTableRowRevision) {
  if (change.rowId !== change.row.id || table.rows.some(row => row.id === change.rowId)
    || !Array.isArray(change.row.cells) || change.row.cells.some(cell => cell.rowSpan !== 1)
    || change.continuations !== undefined && !Array.isArray(change.continuations)) {
    throw new RangeError('归档表格行的内容或标识无效。')
  }
  assertDocumentArchivedTableContent(documentArchivedTableRowBlocks(change), true)
  validateDocumentArchivedTableRevisions(change)
  const grid = documentTableGrid(table), coverage = new Map<string, DocumentTableArchivedContinuation>()
  const rowGrid = documentTableGrid({ rows: [{ ...change.row, cells: [...change.row.cells, ...(change.continuations ?? []).map(entry => ({
    id: entry.ownerCellId, columnIndex: entry.column, rowSpan: 1, colSpan: entry.colSpan, blocks: [], style: {},
  }))].sort((left, right) => (left.columnIndex ?? 0) - (right.columnIndex ?? 0)) }] })
  const headers = table.headerRowCount ?? 0
  if (!Number.isSafeInteger(at) || at < 0 || at > table.rows.length || rowGrid.columnCount !== grid.columnCount
    || (change.header ? at > headers : at < headers)) throw new RangeError('归档表格行与当前位置的网格或表头冲突。')
  const cells = new Map(grid.anchors.map(owner => [owner.cell.id, owner]))
  const restarts = new Set(change.mergeRestarts ?? [])
  if (restarts.size !== (change.mergeRestarts?.length ?? 0) || [...restarts].some(id => {
    const archived = rowGrid.anchors.find(entry => entry.cell.id === id), live = cells.get(id)
    return !archived || !change.row.cells.includes(archived.cell) || live && (live.row !== at
      || live.column !== archived.column || live.colSpan !== archived.colSpan)
  }) || change.row.cells.some(cell => cells.has(cell.id) && !restarts.has(cell.id))) {
    throw new RangeError('归档单元格标识或纵向合并起点与当前行冲突。')
  }
  for (const entry of change.continuations ?? []) {
    const owner = cells.get(entry.ownerCellId), content = entry.content
    if ((owner ? owner.row > at || owner.row + owner.rowSpan < at || owner.column !== entry.column || owner.colSpan !== entry.colSpan : !entry.detached)
      || entry.detached !== undefined && typeof entry.detached !== 'boolean'
      || coverage.has(entry.ownerCellId) || content && (content.version !== 1 || content.ownerCellId !== entry.ownerCellId
        || content.rowId !== change.rowId || content.colSpan !== entry.colSpan || !Array.isArray(content.blocks))) {
      throw new RangeError('归档续格与当前合并单元格不一致。')
    }
    coverage.set(entry.ownerCellId, entry)
  }
  if (grid.anchors.some(owner => owner.row < at && at < owner.row + owner.rowSpan && !coverage.has(owner.cell.id))) {
    throw new RangeError('归档表格行会切断当前合并单元格。')
  }
  return { grid, rowGrid, cells, coverage, restarts }
}

export function restoreDocumentArchivedTableRow(table: DocumentTable, at: number, change: DocumentDeletedTableRowRevision): void {
  const { grid, rowGrid, cells, coverage, restarts } = validateDocumentArchivedTableRow(table, at, change)
  const archivedRow = cloneModel(change.row)
  if (change.header) table.headerRowCount = (table.headerRowCount ?? 0) + 1
  if (at === 0) table.titleRow = false
  if (table.rowStyles || change.rowStyle) {
    table.rowStyles = Array.from({ length: table.rows.length }, (_row, index) => table.rowStyles?.[index] ?? {})
    table.rowStyles.splice(at, 0, change.rowStyle ?? {})
  }
  const rows = [...table.rows]
  rows.splice(at, 0, archivedRow)
  if (!coverage.size && !restarts.size) { table.rows = rows; return }
  const replacements = new Map(archivedRow.cells.map(cell => [cell.id, cell]))
  const active = grid.anchors.map(owner => {
    const id = owner.cell.id, continuation = coverage.get(id)
    if (restarts.has(id) || continuation && owner.row === at) {
      const replacement = replacements.get(id)
        ?? { ...owner.cell, blocks: cloneModel(continuation?.content?.blocks ?? [createParagraph()]),
          style: { ...owner.cell.style, nativeProperties: continuation?.nativeProperties } }
      demoteDocumentTableRowAnchor(replacement, owner.cell, table.rows[owner.row]!.id)
      replacements.delete(id)
      return { ...owner, cell: replacement, row: at, rowSpan: owner.rowSpan + 1 }
    }
    return { ...owner, row: owner.row >= at ? owner.row + 1 : owner.row,
      rowSpan: owner.rowSpan + Number(!!continuation) }
  })
  rebuildDocumentTableRows(table, [...active, ...rowGrid.anchors.flatMap(owner => {
    const id = owner.cell.id, continuation = coverage.get(id)
    const cell = replacements.get(id) ?? (continuation && !cells.has(id) ? {
      id, blocks: cloneModel(continuation.content?.blocks ?? [createParagraph()]), rowSpan: 1, colSpan: owner.colSpan,
      style: continuation.nativeProperties ? { nativeProperties: continuation.nativeProperties } : {},
    } : undefined)
    return cell ? [{ ...owner, cell, row: at }] : []
  })], rows)
  for (const [cellId, entry] of coverage) {
    const owner = cells.get(cellId)
    if (!owner) continue
    const cell = owner.cell, offset = at - owner.row
    if (offset === 0) continue
    if (entry.content) cell.style.nativeContinuationContent = { ...cell.style.nativeContinuationContent, [offset]: cloneModel(entry.content) }
    if (entry.nativeProperties) cell.style.nativeContinuations = { ...cell.style.nativeContinuations as Record<string, unknown>,
      [offset]: { ...entry.nativeProperties, ownerCellId: cellId, rowId: change.rowId, colSpan: entry.colSpan } }
  }
}

function demoteDocumentTableRowAnchor(replacement: DocumentCell, live: DocumentCell, rowId: string): void {
  if (live.blocks.length || live.style.nativeContinuationContent) {
    replacement.style.nativeContinuationContent = {
      ...Object.fromEntries(documentTableContinuationEntries(live).map(({ offset, content }) => [offset + 1, content])),
      1: { version: 1, ownerCellId: live.id, rowId, colSpan: live.colSpan, blocks: live.blocks },
    }
  }
  const native = live.style.nativeContinuations as Record<string, unknown> | undefined
  if (native || live.style.nativeProperties) {
    replacement.style.nativeContinuations = {
      ...Object.fromEntries(Object.entries(native ?? {}).map(([offset, properties]) => [Number(offset) + 1, properties])),
      ...(live.style.nativeProperties ? { 1: { ...live.style.nativeProperties, ownerCellId: live.id, rowId, colSpan: live.colSpan } } : {}),
    }
  }
}

export function documentTableRowRevisionBlocks(block: DocumentBlock, row: number): DocumentBlock[] {
  const table = tableForBlock(block)
  if (!table?.rows[row]) return []
  return documentTablePhysicalRowBlocks(documentTableGrid(table), row)
}

export function documentTablePhysicalRowBlocks(grid: DocumentTableGrid, row: number): DocumentBlock[] {
  return grid.rows[row]!.flatMap(owner => {
    if (owner.row === row) return owner.cell.blocks
    return documentTableContinuationEntries(owner.cell).find(entry => entry.offset === row - owner.row)?.content.blocks ?? []
  })
}

export function supportsDocumentTableRowRevision(block: DocumentBlock, row: number): boolean {
  const table = tableForBlock(block)
  if (!table?.rows[row] || table.rows.length < 2) return false
  try {
    assertDocumentArchivedTableContent(documentTableRowRevisionBlocks(block, row), true)
    return true
  } catch (error) {
    if (!(error instanceof TypeError || error instanceof RangeError)) throw error
    return false
  }
}

/** A tracked insertion can occupy a continuation of an existing merged cell. */
export function supportsDocumentTableRowInsertionRevision(block: DocumentBlock, row: number): boolean {
  const table = tableForBlock(block)
  return !!table?.rows[row] && table.rows.length > 1 && documentTableRowRevisionBlocks(block, row).every(supportedRevisionParagraph)
}

export function* documentRevisionTableBlocks(blocks: readonly DocumentBlock[]): Generator<DocumentBlock> {
  for (const block of blocks) {
    if (block.type === DocBlockType.Table) yield block
    for (const children of documentBlockChildContainers(block)) yield* documentRevisionTableBlocks(children)
  }
}
