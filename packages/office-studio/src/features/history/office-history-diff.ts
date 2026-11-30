import type { CellRange, DocumentBlock, DocumentModel, WorkbookModel } from '../../domain/model'
import { OfficeServerError, cloneSyncValue, syncIdentity, syncInteger, syncProtocol, syncRecord,
  type SyncValue } from '../collaboration/office-server-protocol'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../document/model/document-block-host'
import { documentBlockChildContainers, isDocumentTextBlock } from '../document/model/document-structural-blocks'
import { documentTableCellContentContainers } from '../document/model/document-table-continuations'
import { runText, tableForBlock, type DocumentSelection, type TextTarget } from '../document/model/document-model'

export const OFFICE_HISTORY_CHANGE_KINDS = ['added', 'removed', 'content', 'format', 'order'] as const
export type OfficeHistoryChangeKind = typeof OFFICE_HISTORY_CHANGE_KINDS[number]
export interface OfficeHistoryChange { kind: OfficeHistoryChangeKind; path: string; beforePath?: string; before?: SyncValue; after?: SyncValue }
export interface OfficeHistoryDifference {
  protocolVersion: 1; kind: 'revisionDiff'; unitId: string; fromRevision: number; sourceRevision: number
  changes: OfficeHistoryChange[]; counts: Record<OfficeHistoryChangeKind, number>
  axisIdentityFallback: boolean
}
export type OfficeHistoryLocation =
  | { kind: 'sheet'; sheetId: string; label: string; range?: CellRange; objectId?: string }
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

function childAt(value: unknown, part: string, arrays?: WeakMap<object, Map<string, unknown>>): unknown {
  if (Array.isArray(value)) {
    if (part.startsWith('@')) {
      const id = part.slice(1)
      if (!arrays) return value.find(item => item && typeof item === 'object' && item.id === id)
      let byId = arrays.get(value)
      if (!byId) {
        byId = new Map()
        for (const item of value) if (item && typeof item === 'object' && typeof item.id === 'string' && !byId.has(item.id)) byId.set(item.id, item)
        arrays.set(value, byId)
      }
      return byId.get(id)
    }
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
  if (value.axisIdentityFallback !== undefined && typeof value.axisIdentityFallback !== 'boolean') throw new OfficeServerError('PROTOCOL_INVALID', '历史差异的行列身份状态无效。')
  const unitId = syncIdentity(value.unitId), fromRevision = syncInteger(value.fromRevision), sourceRevision = syncInteger(value.sourceRevision)
  if (expected && (unitId !== expected.unitId || fromRevision !== expected.fromRevision || sourceRevision !== expected.sourceRevision)) throw new OfficeServerError('HISTORY_STALE_RESULT', '历史差异结果与选中的版本不一致。')
  const counts: Record<OfficeHistoryChangeKind, number> = { added: 0, removed: 0, content: 0, format: 0, order: 0 }
  const changes = value.changes.map((item): OfficeHistoryChange => {
    syncRecord(item, '历史变更')
    if (!OFFICE_HISTORY_CHANGE_KINDS.includes(item.kind as OfficeHistoryChangeKind)) throw new OfficeServerError('PROTOCOL_INVALID', '历史差异包含未知分类。')
    const kind = item.kind as OfficeHistoryChangeKind, hasBefore = Object.hasOwn(item, 'before'), hasAfter = Object.hasOwn(item, 'after')
    decodeOfficeHistoryPointer(item.path)
    if (item.beforePath !== undefined) {
      if (!hasBefore || !hasAfter) throw new OfficeServerError('PROTOCOL_INVALID', '单边变更不能指定另一个原地址。')
      decodeOfficeHistoryPointer(item.beforePath)
    }
    if (kind === 'added' && !hasAfter || kind === 'removed' && !hasBefore || (kind === 'content' || kind === 'order') && (!hasBefore || !hasAfter)
      || kind === 'format' && !hasBefore && !hasAfter) throw new OfficeServerError('PROTOCOL_INVALID', '历史差异缺少原值或新值。')
    if (kind === 'order') for (const side of [item.before, item.after]) {
      if (!Array.isArray(side) || side.some(id => typeof id !== 'string' || !id) || new Set(side).size !== side.length) throw new OfficeServerError('PROTOCOL_INVALID', '历史作者顺序包含无效或重复身份。')
    }
    counts[kind]++
    return { kind, path: item.path as string, ...(typeof item.beforePath === 'string' ? { beforePath: item.beforePath } : {}),
      ...(hasBefore ? { before: item.before } : {}), ...(hasAfter ? { after: item.after } : {}) }
  })
  return { protocolVersion: 1, kind: 'revisionDiff', unitId, fromRevision, sourceRevision, changes, counts,
    axisIdentityFallback: value.axisIdentityFallback === true }
}

function columnLabel(column: number): string {
  let label = '', value = column + 1
  while (value > 0) { const digit = (value - 1) % 26; label = String.fromCharCode(65 + digit) + label; value = Math.floor((value - 1) / 26) }
  return label
}
const addressLabel = (row: number, column: number) => `${columnLabel(column)}${row + 1}`
const record = (value: unknown): Record<string, unknown> | undefined => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined
const rowProperties = new Set(['rowHeights', 'rowStyles', 'rowHeightSpans', 'rowStyleSpans', 'rowAutoHeightSpans', 'rowHiddenSpans'])
const columnProperties = new Set(['columnWidths', 'columnStyles', 'columnWidthSpans', 'columnStyleSpans', 'columnHiddenSpans'])

function sheetRange(parts: readonly string[], values: readonly unknown[]): CellRange | undefined {
  const coordinate = parts[0] === 'sheets' && parts[2] === 'cells' ? /^(\d+):(\d+)$/u.exec(parts[3] ?? '') : undefined
  if (coordinate) {
    const row = Number(coordinate[1]), col = Number(coordinate[2])
    if (row < 1_048_576 && col < 16_384) return { startRow: row, startCol: col, endRow: row, endCol: col }
    return undefined
  }
  const property = parts[2] ?? ''
  if (parts[0] === 'sheets' && (rowProperties.has(property) || columnProperties.has(property))) {
    const span = record(values[4])
    const point = /^(?:0|[1-9]\d*)$/u.test(parts[3] ?? '') ? Number(parts[3]) : undefined
    const start = typeof span?.start === 'number' ? span.start : point
    const end = typeof span?.end === 'number' ? span.end : start
    if (start !== undefined && end !== undefined && start >= 0 && end >= start) {
      if (rowProperties.has(property) && end < 1_048_576) return { startRow: start, endRow: end, startCol: 0, endCol: 0 }
      if (columnProperties.has(property) && end < 16_384) return { startRow: 0, endRow: 0, startCol: start, endCol: end }
    }
  }
  for (let index = values.length - 1; index >= 0; index--) {
    const value = record(values[index])
    if (!value) continue
    const ranges = Array.isArray(value.ranges) ? value.ranges : []
    const range = record(value.range) ?? record(value.outputRange) ?? record(ranges[0]) ?? value
    const anchor = record(value.anchor) ?? record(value.position)
    const row = range.startRow ?? anchor?.row, column = range.startCol ?? anchor?.column ?? anchor?.col
    const endRow = range.endRow ?? row, endCol = range.endCol ?? column
    if (typeof row === 'number' && typeof column === 'number' && typeof endRow === 'number' && typeof endCol === 'number'
      && [row, column, endRow, endCol].every(item => Number.isSafeInteger(item) && item >= 0)
      && endRow >= row && endCol >= column && endRow < 1_048_576 && endCol < 16_384) {
      return { startRow: row, startCol: column, endRow, endCol }
    }
  }
}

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
  const arrays = new WeakMap<object, Map<string, unknown>>()
  const sheets = new Map(model.kind === 'workbook' ? model.sheets.map(sheet => [sheet.id, sheet] as const) : [])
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
        } else {
          for (const content of documentBlockChildContainers(block)) visit(content, host, tableHost, ancestry)
          if (!documents.has(block.id)) documents.set(block.id, { location: { kind: 'document', label: block.id, blockId: block.id, host } })
        }
      }
    }
    visit(model.blocks)
    for (const stored of documentStoredBlockHosts(model)) visit(stored.blocks, stored.host)
  }
  return (change, side = 'after') => {
    const parts = decodeOfficeHistoryPointer(side === 'before' ? change.beforePath ?? change.path : change.path)
    const values: unknown[] = [model]
    for (const part of parts) values.push(childAt(values.at(-1), part, arrays))
    if (model.kind === 'workbook') {
      const object = record(values[parts[0] === 'sheets' ? 4 : 2])
      const workbookObjectSheet = object?.hostSheetId ?? object?.sheetId ?? record(object?.anchor)?.sheetId ?? record(object?.scope)?.sheetId
      const sheetId = parts[0] === 'sheets' ? record(values[2])?.id : workbookObjectSheet
      const selectedSheet = typeof sheetId === 'string' ? sheets.get(sheetId) : undefined
      if (!selectedSheet) return { kind: 'unit', label: model.name || '工作簿设置' }
      const range = sheetRange(parts, values)
      let label = selectedSheet.name
      if (range) {
        label += `!${addressLabel(range.startRow, range.startCol)}`
        if (range.endRow !== range.startRow || range.endCol !== range.startCol) label += `:${addressLabel(range.endRow, range.endCol)}`
      }
      return { kind: 'sheet', sheetId: selectedSheet.id, label, ...(range ? { range } : {}),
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
