import { DocBlockType, DocHostKind, DocRevisionKind, isDocumentRevisionKind } from '../domain/document-kinds'
import type { DocumentBlock, DocumentModel, InlineRun } from '../domain/model'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { documentDeletedTableArchive, documentDeletedTableParagraphs, removeImportedDeletedTable, validateDocumentDeletedTableRevision,
  type DocumentDeletedTableMark, type DocumentDeletedTableRevision } from '../features/document/model/document-deleted-tables'
import { runText, tableForBlock } from '../features/document/model/document-model'
import { documentRevisionInlineText, type DocumentTrackedRevision } from '../features/document/model/document-revisions'
import { importedDocumentParagraphFormat } from './document-native-paragraph-formats'
import { documentTableGrid } from '../features/document/model/document-table-grid'
import { documentArchivedTableParagraphs, documentArchivedTableRowBlocks, documentRevisionTableBlocks, supportsDocumentTableRowInsertionRevision, validateDocumentArchivedTableRow,
  type DocumentTableArchivedContinuation, type DocumentTableRowRevision } from '../features/document/model/document-table-row-revisions'
import { normalizeDocumentTable } from './documentTables'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../features/document/services/document-block-host'
import { projectParsedDocumentFieldRanges } from './documentTextProjection'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const list = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const string = (value: unknown): string | undefined => typeof value === 'string' ? value : undefined
const key = (part: unknown, story: unknown, path: unknown) => JSON.stringify([part, story, path])

interface WholeTableImport {
  change: DocumentDeletedTableRevision
  native: unknown[]
  proofs: Record<string, unknown>[]
}

export function importedWholeDocumentTables(model: DocumentModel, revisions: readonly unknown[],
  normalizeRun: (run: unknown, id: string) => InlineRun, normalizeBlock?: (block: unknown, id: string) => DocumentBlock): WholeTableImport[] {
  const deleted = new Map<string, unknown[]>()
  for (const native of revisions) {
    const revision = record(native), refs = list(revision.sourceRefs), ref = record(refs[0])
    if (revision.scope !== 'table_row' || revision.kind !== DocRevisionKind.Deletion || refs.length !== 1
      || typeof ref.nodeId !== 'string' || ref.offsetEncoding !== 'utf-16' || ref.start != null || ref.end != null) continue
    const owner = key(ref.partName, ref.story, ref.nodeId), previous = deleted.get(owner) ?? []
    previous.push(native); deleted.set(owner, previous)
  }
  const result: WholeTableImport[] = []
  for (const { blocks, host } of [{ blocks: model.blocks, host: undefined }, ...documentStoredBlockHosts(model)]) {
    if (host && host.kind !== DocHostKind.Story) continue
    const planned: Array<{ at: number; block: DocumentBlock; result: WholeTableImport }> = []
    for (const [at, block] of blocks.entries()) {
      const table = tableForBlock(block)
      if (!table) continue
      const details = record(record(block.metadata.source).details)
      const evidence = list(record(details.nativeTableProperties).wholeDeletion).map(record)
      if (!evidence.length || evidence.length !== table.rows.length) continue
      const ownerRefs = list(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs)
      if (ownerRefs.length !== 1) continue
      const ref = record(ownerRefs[0])
      const source = deleted.get(key(ref.partName, ref.story, ref.nodeId))
      if (source?.length !== evidence.length) continue
      const origins = new Map(source.map(value => [record(value).sourceIndex, value]))
      const rows: DocumentDeletedTableMark[] = [], records: unknown[] = [], proofs: Record<string, unknown>[] = []
      for (const [index, row] of evidence.entries()) {
        const native = origins.get(index), revision = record(native), marker = record(row.marker)
        const original = record(list(revision.content)[0])
        if (!native || !string(revision.id) || row.sourceIndex !== index || !matchesMarker(marker, revision)
          || original.type !== DocBlockType.Table || original.blockId !== String(ref.nodeId) + '/removed-row/' + index
          || list(original.rows).length !== 1 || !Array.isArray(row.cellTexts)) break
        records.push(native)
        rows.push({ id: string(revision.id)!, rowId: table.rows[index]!.id, author: string(marker.author) ?? '',
          date: string(marker.date), sourceAuthorId: string(marker.sourceAuthorId) })
        const cellRevisions = list(row.cellRevisions), cellFormats = list(row.cellFormats)
        const includesText = cellRevisions.some(cell => list(cell).some(paragraph => list(paragraph).length))
        const includesFormats = cellFormats.some(cell => list(cell).some(paragraph => paragraph != null))
        proofs.push({ blockId: block.id, ownerRefs, sourceRow: index, cellTexts: row.cellTexts,
          ...(includesText ? { cellRevisions } : {}), ...(includesFormats ? { cellFormats } : {}),
          ...(typeof row.structureXml === 'string' ? { structureXml: row.structureXml } : {}),
          revision: { ...revision, sourceAuthorId: string(marker.sourceAuthorId) } })
      }
      if (rows.length !== evidence.length) continue
      const id = string(record(records[0]).id)! + '-whole-table'
      const change = documentDeletedTableArchive(block, blocks, host, id, rows)
      const paragraphs = documentDeletedTableParagraphs(change.block)
      const children = importedArchivedRowText(paragraphs, id, normalizeRun)
      const formats = importedArchivedRowFormats(paragraphs, id, normalizeBlock)
      if (children.length) change.changes = children
      if (formats.length) change.paragraphFormats = formats
      validateDocumentDeletedTableRevision(change)
      planned.push({ at, block, result: { change, native: records, proofs } })
    }
    if (!planned.length) continue
    const removed = new Set(planned.map(item => item.block.id))
    for (const { at, result } of planned) {
      result.change.beforeBlockId = blocks.slice(at + 1).find(block => !removed.has(block.id))?.id
      result.change.afterBlockId = blocks.slice(0, at).reverse().find(block => !removed.has(block.id))?.id
    }
    for (const { block } of planned) removeImportedDeletedTable(blocks, block)
    if (host) {
      const scoped = documentModelForStoredBlockHost(model, host)
      applyDocumentBlockHostModel(model, host, { ...scoped, blocks }, { stored: true })
    }
    result.push(...planned.map(item => item.result))
  }
  return result
}

export function importedDocumentTableRows(model: DocumentModel, revisions: readonly unknown[],
  normalizeRun: (run: unknown, id: string) => InlineRun, normalizeBlock?: (block: unknown, id: string) => DocumentBlock) {
  const owners = new Map<string, { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[] }>()
  const sources = new Set<string>()
  const result = new Map<unknown, { change: DocumentTableRowRevision; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[];
    sourceRow: number; cellTexts?: unknown[]; cellRevisions?: unknown[]; cellFormats?: unknown[]; structureXml?: string }>()
  const scopes = [{ blocks: model.blocks, host: undefined }, ...documentStoredBlockHosts(model).filter(entry => entry.host.kind === DocHostKind.Story)]
  for (const { blocks, host } of scopes) for (const block of documentRevisionTableBlocks(blocks)) {
    const ownerRefs = list(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs)
    for (const item of ownerRefs) {
      const ref = record(item), source = key(ref.partName, ref.story, ref.nodeId)
      if (sources.has(source)) owners.delete(source)
      else if (typeof ref.partName === 'string' && typeof ref.nodeId === 'string'
        && (host?.kind === DocHostKind.Story ? ref.story === (host.story.toLowerCase().endsWith('header') ? 'header' : 'footer') : ref.story === 'body')) {
        owners.set(source, { block, host, ownerRefs })
      }
      sources.add(source)
    }
  }
  const pending = new Map<string, unknown[]>(), tableRows = new Map<string, Set<string>>(), rowCounts = new Map<string, number>()
  const archivedMergeOwners = new Map<string, Map<string, number>>()
  for (const native of revisions) {
    const revision = record(native)
    const id = string(revision.id), refs = list(revision.sourceRefs).map(record), first = refs[0]
    const kind = revision.kind
    if (revision.scope !== 'table_row' || !isDocumentRevisionKind(kind) || !id || !first) continue
    const path = string(first.nodeId), match = path && /^(.*)\/row\/(\d+)\/cell\/0$/u.exec(path)
    if (first.offsetEncoding !== 'utf-16' || first.start != null || first.end != null) continue
    const tablePath = kind === DocRevisionKind.Deletion ? path : match?.[1]
    const owner = tablePath && owners.get(key(first.partName, first.story, tablePath))
    const table = owner && tableForBlock(owner.block)
    if (!owner || !table) continue
    const details = record(record(owner.block.metadata.source).details), nativeTable = record(details.nativeTableProperties)
    const date = string(revision.date)
    const common = { id, tableId: owner.block.id, author: string(revision.author) ?? '', ...(date === undefined ? {} : { date }) }
    let change: DocumentTableRowRevision, sourceRow: number, cellTexts: unknown[] | undefined, cellRevisions: unknown[] | undefined,
      cellFormats: unknown[] | undefined, structureXml: string | undefined
    if (kind === DocRevisionKind.Insertion) {
      sourceRow = Number(match?.[2])
      const row = table.rows[sourceRow], rowSource = record(list(nativeTable.rows)[sourceRow]), proof = record(rowSource.insertionRevision)
      if (!row || !Number.isSafeInteger(sourceRow) || !supportsDocumentTableRowInsertionRevision(owner.block, sourceRow)
        || !matchesMarker(proof, revision) || refs.length !== list(rowSource.cells).length
        || !refs.every((ref, i) => ref.partName === first.partName && ref.story === first.story
          && ref.nodeId === `${tablePath}/row/${sourceRow}/cell/${i}` && ref.offsetEncoding === 'utf-16' && ref.start == null && ref.end == null)) continue
      change = { ...common, kind, rowId: row.id, sourceAuthorId: string(proof.sourceAuthorId) }
      const covered = tableRows.get(change.tableId) ?? new Set<string>()
      covered.add(change.rowId); tableRows.set(change.tableId, covered)
      rowCounts.set(change.tableId, table.rows.length)
    } else {
      if (!normalizeBlock || refs.length !== 1 || typeof revision.sourceIndex !== 'number' || !Number.isSafeInteger(revision.sourceIndex)) continue
      sourceRow = revision.sourceIndex
      const archives = list(nativeTable.deletedRows).map(record).filter(row => row.sourceIndex === sourceRow)
      const archive = archives[0], content = list(revision.content), previous = record(content[0])
      if (archives.length !== 1 || !archive || content.length !== 1 || previous.type !== DocBlockType.Table) continue
      const proof = record(archive.marker), rawTable = record(archive.table), at = archive.beforeIndex
      structureXml = string(archive.structureXml)
      cellTexts = list(archive.cellTexts)
      if (typeof at !== 'number' || !Number.isSafeInteger(at) || at < 0 || at > table.rows.length
        || !matchesMarker(proof, revision) || previous.blockId !== `${tablePath}/removed-row/${sourceRow}`
        || rawTable.id !== previous.blockId || list(previous.rows).length !== 1 || !cellTexts.length
        || cellTexts.length !== list(record(list(previous.rows)[0]).cells).length
        || !cellTexts.every(cell => Array.isArray(cell) && cell.every(paragraph => typeof paragraph === 'string'))) continue
      try {
        const restored = normalizeDocumentTable(rawTable, `${owner.block.id}-deleted-${sourceRow}`, normalizeBlock)
        const row = restored.rows[0]
        if (!row || restored.rows.length !== 1) continue
        const archiveProps = record(record(rawTable.details).nativeTableProperties)
        const sourceCells = list(record(list(archiveProps.rows)[0]).cells).map(record)
        const mergeSources = sourceCells.filter(source => source.verticalMerge === 'continue' || source.verticalMerge === 'restart')
        const continuations: DocumentTableArchivedContinuation[] = []
        const mergeRestarts: string[] = []
        if (mergeSources.length) {
          const grid = documentTableGrid(table), detached = documentTableGrid(restored), removed = new Set<string>()
          const previousRow = list(record(list(nativeTable.rows)[at - 1]).cells).map(record)
          const liveRow = list(record(list(nativeTable.rows)[at]).cells).map(record)
          let origins = archivedMergeOwners.get(owner.block.id)
          if (!origins) {
            origins = archivedMergeSourceRows(nativeTable)
            archivedMergeOwners.set(owner.block.id, origins)
          }
          for (const source of mergeSources) {
            if (typeof source.columnIndex !== 'number') throw new RangeError('删除行续格缺少当前合并坐标。')
            const column = source.columnIndex, previous = detached.cellAt(0, column)
            if (!previous || previous.column !== column || previous.colSpan !== source.columnSpan || removed.has(previous.cell.id)) {
              throw new RangeError('删除行缺少原生纵向合并格。')
            }
            const promoted = liveRow.find(cell => cell.columnIndex === column && cell.columnSpan === source.columnSpan)
            const promotion = promoted?.promotedFromDeletedRow
            const origin = origins.get(JSON.stringify([sourceRow, column, source.columnSpan]))
            const archivedOwner = origin === undefined ? undefined : owner.block.id + '/archived-merge/' + origin + '/' + column
            if (source.verticalMerge === 'restart') {
              if (promotion === sourceRow) {
                const active = grid.cellAt(at, column)
                if (!active || active.row !== at || active.column !== column || active.colSpan !== previous.colSpan) {
                  throw new RangeError('删除行的纵向合并起点缺少匹配的存活续格。')
                }
                previous.cell.id = active.cell.id
              } else if (archivedOwner) {
                previous.cell.id = archivedOwner
              }
              if (archivedOwner || promotion === sourceRow) mergeRestarts.push(previous.cell.id)
              continue
            }
            const leading = origin !== undefined && promotion === origin
            const archived = !!archivedOwner && !leading
            const active = grid.cellAt(leading ? at : at - 1, column)
            if (!archived && (!active || active.column !== column || active.colSpan !== previous.colSpan
              || !(leading ? active.row === at : previousRow.some(cell => cell.columnIndex === column && cell.columnSpan === active.colSpan
                && (cell.verticalMerge === 'restart' || cell.verticalMerge === 'continue'))))) {
              throw new RangeError('删除行续格和仍存的合并单元格不一致。')
            }
            const id = archived ? archivedOwner! : active!.cell.id
            const nativeProperties = record(previous.cell.style.nativeProperties), blocks = source.syntheticTail === true ? [] : previous.cell.blocks
            continuations.push({ ownerCellId: id, column, colSpan: previous.colSpan,
              ...(blocks.length ? { content: { version: 1, ownerCellId: id, rowId: row.id, colSpan: previous.colSpan, blocks } } : {}),
              ...(Object.keys(nativeProperties).length ? { nativeProperties } : {}), ...(archived ? { detached: true } : {}) })
            removed.add(previous.cell.id)
          }
          row.cells = row.cells.filter(cell => !removed.has(cell.id))
        }
        change = { ...common, kind, rowId: row.id, row, sourceAuthorId: string(proof.sourceAuthorId),
          beforeRowId: table.rows[at]?.id ?? null, header: (restored.headerRowCount ?? 0) === 1, rowStyle: restored.rowStyles?.[0],
          ...(continuations.length ? { continuations } : {}), ...(mergeRestarts.length ? { mergeRestarts } : {}) }
        const archivedBlocks = documentArchivedTableRowBlocks(change)
        projectParsedDocumentFieldRanges(archivedBlocks)
        const blocks = documentArchivedTableParagraphs(archivedBlocks)
        const children = importedArchivedRowText(blocks, change.id, normalizeRun)
        if (children.length) {
          if (!Array.isArray(archive.cellRevisions) || archive.cellRevisions.length !== cellTexts.length) continue
          change.children = children
          cellRevisions = archive.cellRevisions
        }
        const formats = importedArchivedRowFormats(blocks, change.id, normalizeBlock)
        if (formats.length) {
          if (!Array.isArray(archive.cellFormats) || archive.cellFormats.length !== cellTexts.length) continue
          change.paragraphFormats = formats
          cellFormats = archive.cellFormats
        }
        validateDocumentArchivedTableRow(table, at, change)
      } catch (error) {
        if (!(error instanceof TypeError || error instanceof RangeError)) throw error
        continue
      }
    }
    const rowKey = JSON.stringify([change.tableId, change.rowId]), matches = pending.get(rowKey) ?? []
    matches.push(native); pending.set(rowKey, matches)
    result.set(native, { change, host: owner.host, ownerRefs: owner.ownerRefs, sourceRow, cellTexts, cellRevisions, cellFormats, structureXml })
  }
  for (const matches of pending.values()) if (matches.length !== 1) for (const native of matches) result.delete(native)
  for (const [native, { change }] of result) {
    // A group that refers to every live row needs whole-table ownership.
    if (change.kind === DocRevisionKind.Insertion && tableRows.get(change.tableId)?.size === rowCounts.get(change.tableId)) result.delete(native)
  }
  return result
}

function importedArchivedRowFormats(blocks: readonly DocumentBlock[], id: string, normalizeBlock?: (block: unknown, id: string) => DocumentBlock) {
  return blocks.flatMap((block, index) => {
    const proof = record(record(block.metadata.source).details).officeParagraphFormatRevision
    if (proof === undefined) return []
    const native = record(proof)
    const value = importedDocumentParagraphFormat(block, { ...native, kind: 'formatting', scope: 'paragraph',
      author: string(native.author), date: string(native.date) }, id + '-format-' + index, normalizeBlock)
    if (!value) throw new RangeError('归档行的段落原属性不匹配。')
    block.metadata.source = value.source
    return [value.revision]
  })
}

/** Reuse a restart only along uninterrupted physical rows at the same live boundary. */
function archivedMergeSourceRows(table: Record<string, unknown>): Map<string, number> {
  const result = new Map<string, number>()
  let active = new Map<string, number>(), previous = -2, boundary: unknown
  for (const archive of list(table.deletedRows).map(record)) {
    const index = archive.sourceIndex
    if (typeof index !== 'number') continue
    if (index !== previous + 1 || archive.beforeIndex !== boundary) active.clear()
    const native = record(record(record(archive.table).details).nativeTableProperties)
    const current = new Map<string, number>()
    for (const cell of list(record(list(native.rows)[0]).cells).map(record)) {
      const band = JSON.stringify([cell.columnIndex, cell.columnSpan])
      const start = cell.verticalMerge === 'restart' ? index : cell.verticalMerge === 'continue' ? active.get(band) : undefined
      if (start === undefined) continue
      current.set(band, start)
      result.set(JSON.stringify([index, cell.columnIndex, cell.columnSpan]), start)
    }
    active = current; previous = index; boundary = archive.beforeIndex
  }
  return result
}

function importedArchivedRowText(blocks: readonly DocumentBlock[], id: string,
  normalizeRun: (run: unknown, id: string) => InlineRun): DocumentTrackedRevision[] {
  const result: DocumentTrackedRevision[] = []
  for (const block of blocks) {
    const source = record(record(block.metadata.source).details).tableRowTextRevisions
    if (source === undefined) continue
    if (!Array.isArray(source)) throw new TypeError('归档行文字修订的原生数据无效。')
    for (const entry of source.map(record)) {
      const startOffset = entry.startOffset, endOffset = entry.endOffset, text = string(entry.text)
      const childId = id + '-text-' + result.length
      if (!text || typeof startOffset !== 'number' || typeof endOffset !== 'number' || !string(entry.sourceId)) {
        throw new TypeError('归档行文字修订缺少原文或偏移。')
      }
      const anchor = { id: childId, blockId: block.id, author: string(entry.author) ?? '',
        sourceAuthorId: string(entry.sourceAuthorId), date: string(entry.date), startOffset, endOffset }
      if (entry.kind === DocRevisionKind.Insertion && runText(block.runs).slice(startOffset, endOffset) === documentRevisionInlineText(text)) {
        result.push({ ...anchor, kind: 'insertion' })
      } else if (entry.kind === DocRevisionKind.Deletion && Array.isArray(entry.runs)) {
        const runs = entry.runs.map((run, index) => {
          const item = normalizeRun(run, childId + '-run-' + index)
          return { ...item, text: documentRevisionInlineText(item.text) }
        })
        if (runText(runs) !== documentRevisionInlineText(text)) throw new RangeError('归档行删除文字与原生记录不一致。')
        result.push({ ...anchor, kind: 'deletion', runs })
      } else throw new RangeError('归档行文字与原生记录不一致。')
    }
  }
  return result
}

function matchesMarker(proof: Record<string, unknown>, revision: Record<string, unknown>): boolean {
  return !!string(proof.sourceId) && proof.sourceId === revision.sourceId
    && string(proof.author) === string(revision.author) && string(proof.date) === string(revision.date)
}
