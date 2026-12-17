import { DocBlockType, DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentBlockHostId, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { blockAtPoint, findDocumentBlock, sameTarget, tableForBlock, type DocumentPoint, type DocumentSelection, type TextTarget } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import { permissionTargetsForBlock, permissionTargetsForImage, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentImageAtom } from '../images/document-image-atom'

const WINDOW_UNITS = 2048
let nextAccessibilityOwner = 0
/** Instance ownership remains distinct even when two apps show the same unit. */
export function createDocumentAccessibilityOwnerId(): string { return `office-document-accessibility-${++nextAccessibilityOwner}` }
export interface DocumentAccessibilityState {
  identity: string
  context: string
  text: string
  selectedText?: string
  selection: string
  offset: number
  windowStart: number
  length: number
  beforeCaret?: string
  afterCaret?: string
  heading?: number
  table?: { row: number; column: number; rows: number; columns: number; rowSpan: number; colSpan: number }
  restricted: boolean
}

function scopeLabel(host?: DocumentAuxiliaryBlockHost): string {
  if (!host) return '正文'
  if (host.kind === DocHostKind.Story) return host.story.toLowerCase().includes('header') ? '页眉' : '页脚'
  const note = host.noteKind === DocNoteKind.Footnote ? '脚注' : '尾注'
  return host.kind === DocHostKind.Note ? note : `${note}分隔符`
}

/** A semantic mirror shares the same author model and permissions as the Canvas.
 * It never becomes another editable document or bypasses scoped view denials. */
export function canReadDocumentAccessibleTarget(source: DocumentModel, model: DocumentModel, target: TextTarget,
  permission?: DocumentPermissionContext): boolean {
  const block = blockAtPoint(model, target)
  return !!block && (!permission || resolveDocumentPermission(source.permissionRules ?? [], permission, 'view',
    permissionTargetsForBlock(source, block.id)).allowed)
}

function cutWindow(text: string, start: number, end: number): string {
  // Keep surrogate pairs intact even when a long authored paragraph is windowed.
  if (start > 0 && /[\uDC00-\uDFFF]/u.test(text[start] ?? '') && /[\uD800-\uDBFF]/u.test(text[start - 1] ?? '')) start--
  if (end < text.length && /[\uD800-\uDBFF]/u.test(text[end - 1] ?? '') && /[\uDC00-\uDFFF]/u.test(text[end] ?? '')) end++
  return text.slice(start, end)
}

/** Only the active paragraph's bounded text is materialized. Large documents
 * retain their Canvas/Worker layout and do not acquire a full editable DOM. */
export function documentAccessibilityState(source: DocumentModel, model: DocumentModel, selection: DocumentSelection,
  options: { host?: DocumentAuxiliaryBlockHost; permission?: DocumentPermissionContext; readOnly?: boolean; page?: number } = {}): DocumentAccessibilityState {
  const point = selection.focus, block = blockAtPoint(model, point)
  const identity = JSON.stringify([source.id, options.host && documentBlockHostId(options.host), point.blockId, point.row, point.col, point.cellBlockId])
  if (!block || !canReadDocumentAccessibleTarget(source, model, point, options.permission)) {
    return { identity, context: '当前位置无查看权限', text: '', selection: '', offset: 0, windowStart: 0, length: 0, restricted: true }
  }
  const length = block.runs.reduce((sum, run) => sum + run.text.length, 0), offset = Math.max(0, Math.min(length, point.offset))
  const windowStart = Math.max(0, Math.min(Math.max(0, length - WINDOW_UNITS), offset - 512)), windowEnd = windowStart + WINDOW_UNITS
  const sameParagraph = sameTarget(selection.anchor, point), start = Math.max(0, Math.min(offset, selection.anchor.offset)), end = Math.min(length, Math.max(offset, selection.anchor.offset))
  const selected = sameParagraph && start < end
  let text = '', selectedText = '', beforeCaret = '', afterCaret = '', at = 0
  for (const run of block.runs) {
    const from = at; at += run.text.length
    if (from >= windowEnd && (!selected || from >= start + WINDOW_UNITS)) break
    const image = documentImageAtom(run)
    if (image && options.permission && !resolveDocumentPermission(source.permissionRules ?? [], options.permission, 'view',
      permissionTargetsForImage(source, image.imageId)).allowed) {
      if (at > windowStart && from < windowEnd) text += '〔图片无查看权限〕'
      continue
    }
    const describe = (value: string) => {
      if (image) return value.replaceAll('\uFFFC', `〔图片：${(image.image.alt || '未命名').slice(0, 256)}〕`)
      const reference = run.metadata?.noteReference
      if (reference && typeof reference === 'object') return value.replaceAll('\uFFFC', '〔注释引用〕')
      return value.replaceAll('\uFFFC', '〔对象〕')
    }
    if (at > windowStart && from < windowEnd) text += describe(cutWindow(run.text, Math.max(0, windowStart - from), Math.min(run.text.length, windowEnd - from)))
    if (at > offset - 2 && from < offset) beforeCaret += run.text.slice(Math.max(0, offset - 2 - from), Math.min(run.text.length, offset - from))
    if (at > offset && from < offset + 2) afterCaret += run.text.slice(Math.max(0, offset - from), Math.min(run.text.length, offset + 2 - from))
    if (selected && at > start && from < end && from < start + WINDOW_UNITS) {
      selectedText += describe(cutWindow(run.text, Math.max(0, start - from), Math.min(run.text.length, end - from, start + WINDOW_UNITS - from)))
    }
  }
  const heading = block.type === DocBlockType.Heading ? Math.max(1, Math.min(6, Math.trunc(block.level || 1))) : undefined
  const kind = heading ? `${heading}级标题` : block.type === DocBlockType.Bullet ? '项目符号列表' : block.type === DocBlockType.Numbered ? '编号列表'
    : block.type === DocBlockType.Checklist ? `复选列表，${block.checklist?.checked ? '已选中' : '未选中'}` : '段落'
  const details = [scopeLabel(options.host), ...(options.page === undefined ? [] : [`第${options.page + 1}页`]), kind]
  let table: DocumentAccessibilityState['table']
  if (point.row !== undefined && point.col !== undefined) {
    const owner = findDocumentBlock(model, point.blockId), data = owner && tableForBlock(owner)
    if (data) {
      const grid = documentTableGrid(data), cell = grid.storedCell(point.row, point.col)
      if (cell) {
        table = { row: cell.row + 1, column: cell.column + 1, rows: grid.rowCount, columns: grid.columnCount, rowSpan: cell.rowSpan, colSpan: cell.colSpan }
        details.push(`表格第${table.row}行第${table.column}列`, `共${table.rows}行${table.columns}列`)
        if (cell.rowSpan > 1 || cell.colSpan > 1) details.push(`合并${cell.rowSpan}行${cell.colSpan}列`)
      }
    }
  }
  if (options.readOnly) details.push('只读')
  const selectedTable = selection.tableSelection?.range
  const selectionLabel = selectedTable ? `已选择表格第${selectedTable.startRow + 1}至${selectedTable.endRow + 1}行，第${selectedTable.startColumn + 1}至${selectedTable.endColumn + 1}列`
    : !sameParagraph ? '已跨段落选择' : selected ? '已选择文字' : offset === 0 ? '段落开头' : offset === length ? '段落末尾' : '插入位置'
  return { identity, context: details.join('，'), text: cutWindow(text, 0, WINDOW_UNITS * 2) || '空段落', selection: selectionLabel, offset, windowStart, length,
    beforeCaret: Array.from(beforeCaret).at(-1)?.replaceAll('\uFFFC', '对象'), afterCaret: Array.from(afterCaret)[0]?.replaceAll('\uFFFC', '对象'),
    ...(selected ? { selectedText: cutWindow(selectedText, 0, WINDOW_UNITS * 2) } : {}), ...(heading ? { heading } : {}), ...(table ? { table } : {}), restricted: false }
}

/** Ctrl+Up reaches the current paragraph start before the previous paragraph;
 * Ctrl+Down reaches the next visible readable paragraph, then the document end. */
export function documentAccessibleParagraphPoint(source: DocumentModel, model: DocumentModel, targets: readonly TextTarget[],
  point: DocumentPoint, direction: -1 | 1, permission?: DocumentPermissionContext): DocumentPoint | undefined {
  const index = targets.findIndex(target => sameTarget(target, point))
  if (index < 0) return undefined
  if (direction < 0 && point.offset > 0 && canReadDocumentAccessibleTarget(source, model, point, permission)) return { ...targets[index]!, offset: 0 }
  for (let at = index + direction; at >= 0 && at < targets.length; at += direction) {
    const target = targets[at]!
    if (canReadDocumentAccessibleTarget(source, model, target, permission)) return { ...target, offset: 0 }
  }
  if (!canReadDocumentAccessibleTarget(source, model, point, permission)) return undefined
  return { ...targets[index]!, offset: direction < 0 ? 0 : blockAtPoint(model, point)!.runs.reduce((sum, run) => sum + run.text.length, 0) }
}

/** Focus/paragraph changes read context; caret movement reads the adjacent scalar.
 * Text changes read the edited window, and selected text is always permission-filtered. */
export function documentAccessibilityAnnouncement(previous: DocumentAccessibilityState | undefined, next: DocumentAccessibilityState): string {
  if (next.restricted) return next.context
  if (!previous || previous.identity !== next.identity || previous.context !== next.context || previous.restricted) return `${next.context}。${next.text}。${next.selection}`
  if (previous.offset === next.offset && previous.text === next.text && previous.selection === next.selection && previous.selectedText === next.selectedText) return ''
  if (next.selectedText !== undefined) return `${next.selection}：${next.selectedText || '空白'}`
  if (next.selection !== '插入位置' || previous.text !== next.text || previous.windowStart !== next.windowStart) return `${next.selection}。${next.text}`
  const character = next.offset >= previous.offset ? next.beforeCaret : next.afterCaret
  return character?.trim() ? character : '空白'
}
