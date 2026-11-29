import type { CellRange, DocumentBlock, DocumentModel, WorkbookModel } from '../../domain/model'
import { OfficeServerError, cloneSyncValue, syncIdentity, syncInteger, syncProtocol, syncRecord,
  type SyncValue } from '../collaboration/office-server-protocol'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../document/model/document-block-host'
import { documentBlockChildContainers, isDocumentTextBlock } from '../document/model/document-structural-blocks'
import { documentTableCellContentContainers } from '../document/model/document-table-continuations'
import { runText, tableForBlock, type DocumentSelection, type TextTarget } from '../document/model/document-model'

export const OFFICE_HISTORY_CHANGE_KINDS = ['added', 'removed', 'content', 'format', 'order'] as const
export type OfficeHistoryChangeKind = typeof OFFICE_HISTORY_CHANGE_KINDS[number]
export interface OfficeHistoryChange { kind: OfficeHistoryChangeKind; path: string; before?: SyncValue; after?: SyncValue }
export interface OfficeHistoryDifference {
  protocolVersion: 1; kind: 'revisionDiff'; unitId: string; fromRevision: number; sourceRevision: number
  changes: OfficeHistoryChange[]; counts: Record<OfficeHistoryChangeKind, number>
}
export type OfficeHistoryLocation =
  | { kind: 'sheet'; sheetId: string; label: string; range: CellRange; objectId?: string }
  | { kind: 'document'; label: string; blockId: string; selection?: DocumentSelection; host?: DocumentAuxiliaryBlockHost }
  | { kind: 'unit'; label: string }

/** Stable author arrays use /@id. Escape decoding is strict so malformed
 * results cannot accidentally select a different object or property. */
export function decodeOfficeHistoryPointer(path: unknown): string[] {
  if (typeof path !== 'string' || path.length > 65_536 || path !== '' && !path.startsWith('/')) throw new OfficeServerError('PROTOCOL_INVALID', '历史差异路径无效。')
  if (!path) return []
  const parts = path.slice(1).split('/')
  if (parts.length > 128) throw new OfficeServerError('RESOURCE_LIMIT', '历史差异路径超过嵌套预算。')
  return parts.map(part => {
    if (/~(?![01])/u.test(part)) throw new OfficeServerError('PROTOCOL_INVALID', '历史差异路径的转义无效。')
    return part.replace(/~1/g, '/').replace(/~0/g, '~')
  })
}

function childAt(value: unknown, part: string): unknown {
  if (Array.isArray(value)) {
    if (part.startsWith('@')) return value.find(item => item && typeof item === 'object' && item.id === part.slice(1))
    return /^(?:0|[1-9]\d*)$/u.test(part) && Number.isSafeInteger(Number(part)) ? value[Number(part)] : undefined
  }
  return value && typeof value === 'object' && Object.hasOwn(value, part) ? Reflect.get(value, part) : undefined
}

export function officeHistoryValueAt(model: unknown, path: string): unknown {
  return decodeOfficeHistoryPointer(path).reduce<unknown>((value, part) => childAt(value, part), model)
}

export function decodeOfficeHistoryDifference(raw: unknown, expected?: { unitId: string; fromRevision: number; sourceRevision: number }): OfficeHistoryDifference {
  const value = cloneSyncValue(raw); syncRecord(value); syncProtocol(value)
  if (value.kind !== 'revisionDiff' || !Array.isArray(value.changes) || value.changes.length > 100_000) throw new OfficeServerError('PROTOCOL_INVALID', '历史差异结果类型或数量无效。')
  const unitId = syncIdentity(value.unitId), fromRevision = syncInteger(value.fromRevision), sourceRevision = syncInteger(value.sourceRevision)
  if (expected && (unitId !== expected.unitId || fromRevision !== expected.fromRevision || sourceRevision !== expected.sourceRevision)) throw new OfficeServerError('HISTORY_STALE_RESULT', '历史差异结果与选中的版本不一致。')
  const counts: Record<OfficeHistoryChangeKind, number> = { added: 0, removed: 0, content: 0, format: 0, order: 0 }
  const changes = value.changes.map((item): OfficeHistoryChange => {
    syncRecord(item, '历史变更')
    if (!OFFICE_HISTORY_CHANGE_KINDS.includes(item.kind as OfficeHistoryChangeKind)) throw new OfficeServerError('PROTOCOL_INVALID', '历史差异包含未知分类。')
    const kind = item.kind as OfficeHistoryChangeKind, hasBefore = Object.hasOwn(item, 'before'), hasAfter = Object.hasOwn(item, 'after')
    decodeOfficeHistoryPointer(item.path)
    if (kind === 'added' && !hasAfter || kind === 'removed' && !hasBefore || (kind === 'content' || kind === 'order') && (!hasBefore || !hasAfter)
      || kind === 'format' && !hasBefore && !hasAfter) throw new OfficeServerError('PROTOCOL_INVALID', '历史差异缺少原值或新值。')
    if (kind === 'order') for (const side of [item.before, item.after]) {
      if (!Array.isArray(side) || side.some(id => typeof id !== 'string' || !id) || new Set(side).size !== side.length) throw new OfficeServerError('PROTOCOL_INVALID', '历史作者顺序包含无效或重复身份。')
    }
    counts[kind]++
    return { kind, path: item.path as string, ...(hasBefore ? { before: item.before } : {}), ...(hasAfter ? { after: item.after } : {}) }
  })
  return { protocolVersion: 1, kind: 'revisionDiff', unitId, fromRevision, sourceRevision, changes, counts }
}

function columnLabel(column: number): string {
  let label = '', value = column + 1
  while (value > 0) { const digit = (value - 1) % 26; label = String.fromCharCode(65 + digit) + label; value = Math.floor((value - 1) / 26) }
  return label
}
const addressLabel = (row: number, column: number) => `${columnLabel(column)}${row + 1}`
const record = (value: unknown): Record<string, unknown> | undefined => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined

/** Changed UTF-16 spans stay on code-point boundaries, including emoji. */
export function officeHistoryChangedTextRange(before: string, after: string, side: 'before' | 'after'): { start: number; end: number } {
  let start = 0, suffix = 0
  const size = Math.min(before.length, after.length)
  while (start < size && before[start] === after[start]) start++
  if (start > 0 && /[\udc00-\udfff]/u.test(before[start] ?? '') && /[\ud800-\udbff]/u.test(before[start - 1] ?? '')) start--
  while (suffix < size - start && before[before.length - suffix - 1] === after[after.length - suffix - 1]) suffix++
  const text = side === 'before' ? before : after
  let end = text.length - suffix
  if (end > 0 && /[\udc00-\udfff]/u.test(text[end] ?? '') && /[\ud800-\udbff]/u.test(text[end - 1] ?? '')) end++
  return { start: Math.min(start, text.length), end: Math.max(Math.min(start, text.length), Math.min(end, text.length)) }
}

interface DocumentHistoryAddress { location: Extract<OfficeHistoryLocation, { kind: 'document' }>; runOffset?: number; runLength?: number }

/** Build paragraph/run and row/cell addresses once per immutable snapshot.
 * Each result then resolves only its bounded path rather than rescanning Docs. */
export function createOfficeHistoryLocator(model: WorkbookModel | DocumentModel): (change: OfficeHistoryChange, side?: 'before' | 'after') => OfficeHistoryLocation {
  const documents = new Map<string, DocumentHistoryAddress>()
  if (model.kind === 'document') {
    const visit = (blocks: DocumentBlock[], host?: DocumentAuxiliaryBlockHost, tableHost?: Omit<TextTarget, 'cellBlockId'>, ancestors: string[] = []) => {
      for (const block of blocks) {
        const ancestry = [...ancestors, block.id], table = tableForBlock(block)
        if (block.type === 'table' && table) {
          table.rows.forEach((row, rowIndex) => row.cells.forEach((cell, columnIndex) => {
            for (const content of documentTableCellContentContainers(cell)) visit(content, host,
              { blockId: block.id, row: rowIndex, col: columnIndex }, [...ancestry, row.id, cell.id])
          }))
        } else if (isDocumentTextBlock(block)) {
          const target: TextTarget = tableHost ? { ...tableHost, cellBlockId: block.id } : { blockId: block.id }
          const text = runText(block.runs), prefix = host ? host.kind === 'story' ? `${host.sectionId} · ${host.story}`
            : host.kind === 'note' ? `${host.noteKind === 'footnote' ? '脚注' : '尾注'} ${host.noteId}` : '注释分隔区' : '正文'
          const location: Extract<OfficeHistoryLocation, { kind: 'document' }> = { kind: 'document', blockId: block.id,
            label: `${prefix} · ${text.slice(0, 48) || block.id}`, ...(host ? { host: { ...host } } : {}),
            selection: { anchor: { ...target, offset: 0 }, focus: { ...target, offset: text.length } } }
          for (const id of ancestry) if (!documents.has(id)) documents.set(id, { location })
          let offset = 0
          for (const run of block.runs) {
            if (typeof run.id === 'string') documents.set(run.id, { location: { ...location,
              selection: { anchor: { ...target, offset }, focus: { ...target, offset: offset + run.text.length } } }, runOffset: offset, runLength: run.text.length })
            offset += run.text.length
          }
        } else for (const content of documentBlockChildContainers(block)) visit(content, host, tableHost, ancestry)
      }
    }
    visit(model.blocks)
    for (const stored of documentStoredBlockHosts(model)) visit(stored.blocks, stored.host)
  }
  return (change, side = 'after') => {
    const parts = decodeOfficeHistoryPointer(change.path), values: unknown[] = [model]
    for (const part of parts) values.push(childAt(values.at(-1), part))
    if (model.kind === 'workbook') {
      const sheetIndex = parts.indexOf('sheets'), sheet = record(values[sheetIndex + 2])
      const sheetId = typeof sheet?.id === 'string' ? sheet.id : parts[sheetIndex + 1]?.startsWith('@') ? parts[sheetIndex + 1]!.slice(1) : undefined
      const object = [...values].reverse().map(record).find(value => typeof value?.sheetId === 'string')
      const selectedSheet = model.sheets.find(candidate => candidate.id === (sheetId ?? object?.sheetId))
      if (!selectedSheet) return { kind: 'unit', label: model.name || '工作簿设置' }
      const cellIndex = parts.indexOf('cells'), key = cellIndex >= 0 ? parts[cellIndex + 1] : undefined
      const coordinates = key && /^(\d+):(\d+)$/u.exec(key)
      const rawRange = record(object?.range), position = record(object?.position)
      const row = coordinates ? Number(coordinates[1]) : typeof rawRange?.startRow === 'number' ? rawRange.startRow : typeof position?.row === 'number' ? position.row : 0
      const column = coordinates ? Number(coordinates[2]) : typeof rawRange?.startCol === 'number' ? rawRange.startCol : typeof position?.col === 'number' ? position.col : 0
      const endRow = typeof rawRange?.endRow === 'number' ? rawRange.endRow : row, endCol = typeof rawRange?.endCol === 'number' ? rawRange.endCol : column
      if (![row, column, endRow, endCol].every(value => Number.isSafeInteger(value) && value >= 0)) return { kind: 'unit', label: selectedSheet.name }
      const label = `${selectedSheet.name}!${addressLabel(row, column)}${endRow !== row || endCol !== column ? ':' + addressLabel(endRow, endCol) : ''}`
      return { kind: 'sheet', sheetId: selectedSheet.id, label, range: { startRow: row, startCol: column, endRow, endCol },
        ...(typeof object?.id === 'string' ? { objectId: object.id } : {}) }
    }
    for (const value of [...values].reverse()) {
      const id = record(value)?.id, address = typeof id === 'string' ? documents.get(id) : undefined
      if (!address) continue
      const location = address.location, textChange = parts.at(-1) === 'text' && typeof change.before === 'string' && typeof change.after === 'string'
      if (textChange && address.runOffset !== undefined && location.selection) {
        const span = officeHistoryChangedTextRange(change.before as string, change.after as string, side)
        return { ...location, selection: { anchor: { ...location.selection.anchor, offset: address.runOffset + Math.min(span.start, address.runLength ?? span.start) },
          focus: { ...location.selection.focus, offset: address.runOffset + Math.min(span.end, address.runLength ?? span.end) } } }
      }
      return { ...location, ...(location.selection ? { selection: { anchor: { ...location.selection.anchor }, focus: { ...location.selection.focus } } } : {}) }
    }
    // Removed objects can still identify a surviving parent through /@id.
    for (const part of [...parts].reverse()) if (part.startsWith('@') && documents.has(part.slice(1))) return documents.get(part.slice(1))!.location
    return { kind: 'unit', label: model.name || '文档设置' }
  }
}
