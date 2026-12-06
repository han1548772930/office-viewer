import type { DocumentBlock, DocumentModel, InlineRun } from '../domain/model'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { runText, tableForBlock } from '../features/document/model/document-model'
import { documentRevisionInlineText, type DocumentTrackedRevision } from '../features/document/model/document-revisions'
import { documentTableGrid } from '../features/document/model/document-table-grid'
import { documentRevisionTableBlocks, supportsDocumentTableRowInsertionRevision, validateDocumentArchivedTableRow,
  type DocumentTableArchivedContinuation, type DocumentTableRowRevision } from '../features/document/model/document-table-row-revisions'
import { normalizeDocumentTable } from './documentTables'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const list = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const string = (value: unknown): string | undefined => typeof value === 'string' ? value : undefined
const key = (part: unknown, story: unknown, path: unknown) => JSON.stringify([part, story, path])

export function importedDocumentTableRows(model: DocumentModel, revisions: readonly unknown[],
  normalizeRun: (run: unknown, id: string) => InlineRun, normalizeBlock?: (block: unknown, id: string) => DocumentBlock) {
  const owners = new Map<string, { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[] }>()
  const sources = new Set<string>()
  const result = new Map<unknown, { change: DocumentTableRowRevision; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[];
    sourceRow: number; cellTexts?: unknown[]; cellRevisions?: unknown[] }>()
  const scopes = [{ blocks: model.blocks, host: undefined }, ...documentStoredBlockHosts(model).filter(entry => entry.host.kind === 'story')]
  for (const { blocks, host } of scopes) for (const block of documentRevisionTableBlocks(blocks)) {
    const ownerRefs = list(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs)
    for (const item of ownerRefs) {
      const ref = record(item), source = key(ref.partName, ref.story, ref.nodeId)
      if (sources.has(source)) owners.delete(source)
      else if (typeof ref.partName === 'string' && typeof ref.nodeId === 'string'
        && (host?.kind === 'story' ? ref.story === (host.story.toLowerCase().endsWith('header') ? 'header' : 'footer') : ref.story === 'body')) {
        owners.set(source, { block, host, ownerRefs })
      }
      sources.add(source)
    }
  }
  const pending = new Map<string, unknown[]>(), tableRows = new Map<string, Set<string>>(), rowCounts = new Map<string, number>()
  for (const native of revisions) {
    const revision = record(native)
    const id = string(revision.id), refs = list(revision.sourceRefs).map(record), first = refs[0]
    const kind = revision.kind
    if (revision.scope !== 'table_row' || kind !== 'insertion' && kind !== 'deletion' || !id || !first) continue
    const path = string(first.nodeId), match = path && /^(.*)\/row\/(\d+)\/cell\/0$/u.exec(path)
    if (first.offsetEncoding !== 'utf-16' || first.start != null || first.end != null) continue
    const tablePath = kind === 'deletion' ? path : match?.[1]
    const owner = tablePath && owners.get(key(first.partName, first.story, tablePath))
    const table = owner && tableForBlock(owner.block)
    if (!owner || !table) continue
    const details = record(record(owner.block.metadata.source).details), nativeTable = record(details.nativeTableProperties)
    const common = { id, tableId: owner.block.id, author: string(revision.author) ?? '', date: string(revision.date) }
    let change: DocumentTableRowRevision, sourceRow: number, cellTexts: unknown[] | undefined, cellRevisions: unknown[] | undefined
    if (kind === 'insertion') {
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
      if (archives.length !== 1 || !archive || content.length !== 1 || previous.type !== 'table') continue
      const proof = record(archive.marker), rawTable = record(archive.table), at = archive.beforeIndex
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
          for (const source of mergeSources) {
            if (typeof source.columnIndex !== 'number') throw new RangeError('删除行续格缺少当前合并坐标。')
            const column = source.columnIndex, previous = detached.cellAt(0, column)
            const promoted = liveRow.find(cell => cell.columnIndex === column && cell.columnSpan === source.columnSpan)
            const promotion = promoted?.promotedFromDeletedRow
            if (source.verticalMerge === 'restart') {
              if (promotion !== sourceRow) continue
              const active = grid.cellAt(at, column)
              if (!active || active.row !== at || !previous || active.column !== column || active.colSpan !== previous.colSpan) {
                throw new RangeError('删除行的纵向合并起点缺少匹配的存活续格。')
              }
              previous.cell.id = active.cell.id
              mergeRestarts.push(active.cell.id)
              continue
            }
            const leading = typeof promotion === 'number' && promotion < sourceRow
            const active = grid.cellAt(leading ? at : at - 1, column)
            if (!active || !previous || active.column !== column || previous.column !== column || active.colSpan !== previous.colSpan
              || !(leading ? active.row === at : previousRow.some(cell => cell.columnIndex === column && cell.columnSpan === active.colSpan
                && (cell.verticalMerge === 'restart' || cell.verticalMerge === 'continue')))
              || source.columnSpan !== active.colSpan || removed.has(previous.cell.id)) throw new RangeError('删除行续格和仍存的合并单元格不一致。')
            const nativeProperties = record(previous.cell.style.nativeProperties), blocks = source.syntheticTail === true ? [] : previous.cell.blocks
            continuations.push({ ownerCellId: active.cell.id, column, colSpan: active.colSpan,
              ...(blocks.length ? { content: { version: 1, ownerCellId: active.cell.id, rowId: row.id, colSpan: active.colSpan, blocks } } : {}),
              ...(Object.keys(nativeProperties).length ? { nativeProperties } : {}) })
            removed.add(previous.cell.id)
          }
          row.cells = row.cells.filter(cell => !removed.has(cell.id))
        }
        change = { ...common, kind, rowId: row.id, row, sourceAuthorId: string(proof.sourceAuthorId),
          beforeRowId: table.rows[at]?.id ?? null, header: (restored.headerRowCount ?? 0) === 1, rowStyle: restored.rowStyles?.[0],
          ...(continuations.length ? { continuations } : {}), ...(mergeRestarts.length ? { mergeRestarts } : {}) }
        const children = importedArchivedRowText(restored, continuations, change.id, normalizeRun)
        if (children.length) {
          if (!Array.isArray(archive.cellRevisions) || archive.cellRevisions.length !== cellTexts.length) continue
          change.children = children
          cellRevisions = archive.cellRevisions
        }
        validateDocumentArchivedTableRow(table, at, change)
      } catch (error) {
        if (!(error instanceof TypeError || error instanceof RangeError)) throw error
        continue
      }
    }
    const rowKey = JSON.stringify([change.tableId, change.rowId]), matches = pending.get(rowKey) ?? []
    matches.push(native); pending.set(rowKey, matches)
    result.set(native, { change, host: owner.host, ownerRefs: owner.ownerRefs, sourceRow, cellTexts, cellRevisions })
  }
  for (const matches of pending.values()) if (matches.length !== 1) for (const native of matches) result.delete(native)
  for (const [native, { change }] of result) {
    // A group that refers to every live row needs whole-table ownership.
    if (change.kind === 'insertion' && tableRows.get(change.tableId)?.size === rowCounts.get(change.tableId)) result.delete(native)
  }
  return result
}

function importedArchivedRowText(table: ReturnType<typeof normalizeDocumentTable>, continuations: readonly DocumentTableArchivedContinuation[],
  id: string, normalizeRun: (run: unknown, id: string) => InlineRun): DocumentTrackedRevision[] {
  const blocks = [...table.rows[0]!.cells.flatMap(cell => cell.blocks), ...continuations.flatMap(entry => entry.content?.blocks ?? [])]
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
      if (entry.kind === 'insertion' && runText(block.runs).slice(startOffset, endOffset) === documentRevisionInlineText(text)) {
        result.push({ ...anchor, kind: 'insertion' })
      } else if (entry.kind === 'deletion' && Array.isArray(entry.runs)) {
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
