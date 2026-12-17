import { SheetDataValidationTypes, isSheetListValidation } from '../../domain/sheet-validation-types.ts'
import { editLayeredSheetLink } from '../sheet-images/sheet-cell-body-layers.ts'
import { sheetCellBodyContent } from '../sheet-images/sheet-cell-body-content.ts'
import { editSheetPictureLink, synchronizeSheetLinkBody, type SheetPictureLinkSelection } from '../sheet-images/sheet-picture-link.ts'
export type { SheetPictureLinkSelection } from '../sheet-images/sheet-picture-link.ts'
import type { ExcelCellView } from '../../services/excelViewAdapter.ts'
import { clearSheetBodyLinks } from '../sheet-images/sheet-cell-body-style.ts'
import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { createCell } from '../../domain/model.ts'
import { editSheetRichTextHyperlink, sheetRichTextHyperlinks, withoutSheetRichTextHyperlink, type SheetHyperlinkSpan } from './sheet-cell-rich-text-hyperlinks.ts'
import { sheetCellRichTextMatches, spliceSheetCellRichText } from './sheet-cell-rich-text-edit.ts'
import { sheetNameDestinations } from './sheet-name-destinations.ts'

export const SET_SHEET_HYPERLINK_COMMAND = 'sheet.command.set-cell-hyperlink'
export const REMOVE_SHEET_HYPERLINK_COMMAND = 'sheet.command.remove-cell-hyperlink'

export const SHEET_HYPERLINK_OPERATIONS = {
  insert: 'sheet.operation.insert-hyperlink', open: 'sheet.operation.open-cell-hyperlink',
  copy: 'sheet.operation.copy-cell-hyperlink',
} as const

export interface SheetHyperlinkRequest {
  unitId?: string; sheetId: string; key: string; expectedUserId: string
  expectedRevision?: number; expectedHistoryGeneration?: number
}
export interface SheetHyperlinkHit {
  key: string; target: string; pictureId?: string; offset?: number; linkId?: string; tooltip?: string; display: string
}
export interface SheetHyperlinkAccess {
  insert: boolean; remove: boolean; copy: boolean; valid: boolean; open: boolean
}

/** Fixed Univer navigation selects a range only when the hyperlink carries one. */
export function sheetHyperlinkTargetIncludesSelection(target: string): boolean {
  target = target.trim()
  if (!target.startsWith('#')) return false
  const query = target.slice(1)
  if (/^(gid|range|rangeid|unitid)=/.test(query) || query.includes('=') && !query.includes('!')) {
    const params = new URLSearchParams(query)
    return !!params.get('range') || !!params.get('rangeid') || !params.get('gid')
  }
  return !!query // A bare defined name can also resolve to a range.
}

/** Re-resolve by drawing identity. Text offsets cannot distinguish adjacent pictures. */
export function sheetPictureLinkAt(cell: ExcelCellView | undefined, key: string, pictureId: string): SheetHyperlinkHit | undefined {
  if (!cell || cell.formula) return
  const atom = sheetCellBodyContent(cell)?.atoms.find(item => item.kind === 'image' && item.image.id === pictureId)
  const picture = atom?.kind === 'image' ? atom : undefined
  // Older snapshots have only the primary slot. An authored body is authoritative.
  const image = picture?.image ?? (!cell.metadata?.publicBody && cell.image?.id === pictureId ? cell.image : undefined)
  if (!image || (image.metadata?.publicDrawing as { visible?: boolean } | undefined)?.visible === false) return
  const link = picture?.link, target = link?.hyperlink ?? cell.hyperlink
  if (!target) return
  const tooltip = link ? link.hyperlinkTooltip : readSheetHyperlinkTooltip(cell)
  return { key, pictureId, target, tooltip, linkId: link?.hyperlinkId, display: image.altText || image.title || target }
}

/** Resolve the exact rich range again before acting. Adjacent runs can share a URL. */
export function sheetHyperlinkHitSpan(hit: SheetHyperlinkHit, text: string, runs: ReadonlyArray<Record<string, unknown>> | null | undefined): SheetHyperlinkSpan | undefined {
  const offset = hit.offset
  if (offset === undefined) return undefined
  const link = sheetRichTextHyperlinks(runs, text).find(item => item.start <= offset && offset < item.end)
  if (!link || link.id !== hit.linkId || link.target !== hit.target || link.display !== hit.display) return undefined
  return { start: link.start, end: link.end, expectedText: text, linkId: link.id }
}

/** CellLinkPopup uses the host location for an internal sheet fragment. */
export function sheetHyperlinkCopyText(target: string, location: string): string | undefined {
  if (!target.startsWith('#')) return normalizeExternalSheetHyperlink(target)
  if (target.length === 1) return undefined
  try {
    const url = new URL(location)
    url.hash = target.slice(1)
    return url.href
  } catch { return undefined }
}

// InsertLinkShortcut in sheets-hyper-link-ui binds K with CTRL_COMMAND only.
export function isSheetHyperlinkShortcut(event: Pick<KeyboardEvent, 'key' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey' | 'isComposing' | 'keyCode' | 'defaultPrevented'>): boolean {
  return !event.defaultPrevented && !event.isComposing && event.keyCode !== 229 && !event.altKey && !event.shiftKey
    && event.ctrlKey !== event.metaKey && event.key.toLowerCase() === 'k'
}

export interface SheetHyperlinkDraft {
  target: string
  display: string
  tooltip?: string
  span?: SheetHyperlinkSpan | SheetPictureLinkSelection
}

export interface SheetHyperlinkAddress { row: number; col: number; span?: SheetHyperlinkSpan | SheetPictureLinkSelection }
export type RemoveSheetHyperlinkInput = { unitId: string; sheetId: string } & (SheetHyperlinkAddress | { targets: readonly SheetHyperlinkAddress[] })

export type SheetHyperlinkTarget =
  | { type: 'external'; url: string }
  | { type: 'internal'; sheetId: string; sheetName: string; range: CellRange; unitId?: string; definedNameId?: string; definedNameScopeId?: string }

export interface SheetHyperlinkWorkbook {
  id?: string
  activeSheetId?: string
  metadata?: Record<string, unknown>
  sheets: ReadonlyArray<Pick<SpreadsheetSheet, 'id' | 'name' | 'rowCount' | 'columnCount' | 'metadata'>>
}
export type SheetHyperlinkWorkbookResolver = (unitId: string) => SheetHyperlinkWorkbook | undefined

export function normalizeExternalSheetHyperlink(value: string): string | undefined {
  const input = value.trim()
  if (!input) return undefined

  try {
    const target = /^[a-z][a-z\d+.-]*:/i.test(input)
      ? input
      : /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(input) ? `mailto:${input}` : `http://${input}`
    if (/\s/.test(target)) return undefined
    const url = new URL(target)
    if (url.protocol === 'http:' || url.protocol === 'https:') {
      return url.hostname && !url.username && !url.password ? url.href : undefined
    }
    if (url.protocol === 'mailto:' && url.pathname) return url.href
  } catch {
    return undefined
  }

  return undefined
}

export function normalizeSheetHyperlinkTarget(value: string, workbook: SheetHyperlinkWorkbook, resolveWorkbook?: SheetHyperlinkWorkbookResolver): string | undefined {
  value = value.trim()
  const external = normalizeExternalSheetHyperlink(value)
  if (external) return external
  const internal = parseSheetHyperlinkTarget(value, workbook, resolveWorkbook)
  if (!internal || internal.type !== 'internal') return undefined
  const unit = internal.unitId && internal.unitId !== workbook.id ? `&unitid=${encodeURIComponent(internal.unitId)}` : ''
  if (internal.definedNameId) return `#rangeid=${encodeURIComponent(internal.definedNameId)}${internal.definedNameScopeId ? `&gid=${encodeURIComponent(internal.definedNameScopeId)}` : ''}${unit}`
  if (!sheetHyperlinkTargetIncludesSelection(value)) return `#gid=${encodeURIComponent(internal.sheetId)}${unit}`
  const range = internal.range
  const address = `${columnLabel(range.startCol)}${range.startRow + 1}${range.startRow === range.endRow && range.startCol === range.endCol ? '' : `:${columnLabel(range.endCol)}${range.endRow + 1}`}`
  return `#gid=${encodeURIComponent(internal.sheetId)}&range=${encodeURIComponent(address)}${unit}`
}

export function parseSheetHyperlinkTarget(value: string, workbook: SheetHyperlinkWorkbook, resolveWorkbook?: SheetHyperlinkWorkbookResolver): SheetHyperlinkTarget | undefined {
  value = value.trim()
  const external = normalizeExternalSheetHyperlink(value)
  if (external) return { type: 'external', url: external }
  if (!value.startsWith('#')) return undefined

  const query = value.slice(1)
  if (/^(gid|range|rangeid|unitid)=/.test(query) || query.includes('=') && !query.includes('!')) {
    const params = new URLSearchParams(query)
    const unitId = params.get('unitid') || undefined
    if (unitId && unitId !== workbook.id) {
      const destination = resolveWorkbook?.(unitId)
      if (!destination) return undefined
      workbook = destination
    }
    const sheetId = params.get('gid')
    if (!sheetId && !params.get('range') && !params.get('rangeid') || params.has('range') && !params.get('range')) return undefined
    const sheet = workbook.sheets.find(candidate => candidate.id === (sheetId || workbook.activeSheetId)) ?? (!sheetId ? workbook.sheets[0] : undefined)
    if (sheetId && !sheet) return undefined
    const definedNameId = params.get('rangeid')
    if (!params.get('range') && definedNameId) {
      const target = resolveSheetHyperlinkDefinedName(workbook, definedNameId, sheet?.id)
      return target ? { ...target, definedNameId, ...(unitId ? { unitId } : {}) } : undefined
    }
    if (!sheet) return undefined
    const range = params.get('range') ? parseHyperlinkRange(params.get('range')!) : { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }
    if (!range || !isRangeInsideSheet(range, sheet)) return undefined
    return { type: 'internal', sheetId: sheet.id, sheetName: sheet.name, range, ...(unitId ? { unitId } : {}) }
  }

  const match = /^#(?:(?:'((?:[^']|'')+)')|([^!]+))!(.+)$/.exec(value)
  if (!match) {
    const named = resolveSheetHyperlinkDefinedName(workbook, query, workbook.activeSheetId)
    return named ? { ...named, definedNameId: query } : undefined
  }
  const sheetName = (match[1]?.replace(/''/g, "'") ?? match[2] ?? '').trim()
  const sheet = workbook.sheets.find(candidate => candidate.name.toLocaleLowerCase() === sheetName.toLocaleLowerCase())
  const range = parseHyperlinkRange(match[3]!)
  if (!sheet) return undefined
  if (!range) {
    const named = resolveSheetHyperlinkDefinedName(workbook, match[3]!, sheet.id)
    return named ? { ...named, definedNameId: match[3]! } : undefined
  }
  if (!isRangeInsideSheet(range, sheet)) return undefined
  return { type: 'internal', sheetId: sheet.id, sheetName: sheet.name, range }
}

/** Resolve stable name IDs through the same name catalog and reference parser as formulas. */
function resolveSheetHyperlinkDefinedName(workbook: SheetHyperlinkWorkbook, id: string, sheetId?: string): Extract<SheetHyperlinkTarget, { type: 'internal' }> | undefined {
  const target = sheetNameDestinations(workbook).hyperlink(id, sheetId)
  if (!target) return undefined
  return { type: 'internal', sheetId: target.sheetId, sheetName: target.sheetName, range: target.range,
    ...(target.scope ? { definedNameScopeId: target.scope } : {}) }
}

export function sheetDefinedNameHyperlink(workbook: SheetHyperlinkWorkbook, name: string): string | undefined {
  const catalog = sheetNameDestinations(workbook)
  const target = catalog.typed(name)
  if (!target) return undefined
  const id = target.id ?? target.name
  if (catalog.hyperlink(id, workbook.activeSheetId)?.key !== target.key) return undefined
  const scope = target.scope ? `&gid=${encodeURIComponent(target.scope)}` : ''
  return `#rangeid=${encodeURIComponent(id)}${scope}`
}

export function canSetSheetHyperlink(sheet: Pick<SpreadsheetSheet, 'dataValidations'>, row: number, col: number, formula?: string | null): boolean {
  if (formula) return false
  return !sheet.dataValidations?.some(rule => (rule.type === SheetDataValidationTypes.Checkbox || isSheetListValidation(rule.type))
    && rule.ranges.some(range => row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol))
}

export function setSheetCellHyperlink(workbook: SheetHyperlinkWorkbook, sheet: SpreadsheetSheet, row: number, col: number, draft: SheetHyperlinkDraft,
  resolveWorkbook?: SheetHyperlinkWorkbookResolver): void {
  assertHyperlinkPosition(sheet, row, col)
  const cell = sheet.cells[`${row}:${col}`] ?? createCell(row, col)
  if (!canSetSheetHyperlink(sheet, row, col, cell.formula)) throw new Error('公式、复选框和下拉验证单元格不支持插入此类超链接。')
  const hyperlink = normalizeSheetHyperlinkTarget(draft.target, workbook, resolveWorkbook)
  if (!hyperlink) throw new Error('请输入有效的外部链接，或指向当前工作簿中有效工作表和单元格的内部链接。')
  const tooltip = draft.tooltip?.trim()
  if (tooltip && tooltip.length > 255) throw new Error('超链接提示不能超过 255 个字符。')
  const previousText = String(cell.value ?? '')
  const metadata = { ...cell.metadata }
  delete metadata.hyperlinkTooltip
  if (draft.span && 'pictureId' in draft.span) {
    sheet.cells[`${row}:${col}`] = editSheetPictureLink(cell, draft.span, { target: hyperlink, tooltip })
    return
  }
  if (draft.span) {
    if (typeof cell.value !== 'string') throw new Error('局部超链接只能应用于单元格文字。')
    const next = editSheetRichTextHyperlink(previousText, cell.richText, draft.span, draft.display, { target: hyperlink, tooltip },
      cell.hyperlink ? { target: cell.hyperlink, tooltip: readSheetHyperlinkTooltip(cell) } : undefined)
    const layered = editLayeredSheetLink(cell, metadata, draft.span, next.value, next.runs, { target: hyperlink, tooltip })
    if (!layered) synchronizeSheetLinkBody(cell, metadata, previousText, next.value, next.runs, draft.span)
    sheet.cells[`${row}:${col}`] = { ...cell, value: next.value, display: next.value, dataType: 'text', cachedDataType: null,
      hyperlink: null, richText: layered ?? next.runs, metadata: Object.keys(metadata).length ? metadata : undefined }
    return
  }
  clearSheetBodyLinks(metadata)
  const value = cell.image && !previousText && !draft.display ? '' : draft.display || cell.display || previousText || hyperlink
  const plain = cell.richText?.map(withoutSheetRichTextHyperlink)
  const richText = plain && sheetCellRichTextMatches(plain, previousText)
    ? value === previousText ? plain : spliceSheetCellRichText(plain, previousText,
      { start: 0, end: previousText.length, text: value, deletedText: previousText, origin: 'programmatic' })
    : undefined
  synchronizeSheetLinkBody(cell, metadata, previousText, value, richText)
  const wholeTooltip = tooltip ?? (cell.hyperlink ? readSheetHyperlinkTooltip(cell) : undefined)
  if (wholeTooltip) metadata.hyperlinkTooltip = wholeTooltip
  sheet.cells[`${row}:${col}`] = { ...cell, value, display: value, dataType: 'text', cachedDataType: null, hyperlink, richText,
    metadata: Object.keys(metadata).length ? metadata : undefined }
}

export function readSheetHyperlinkTooltip(cell: { metadata?: Record<string, unknown> | null } | undefined): string | undefined {
  const value = cell?.metadata?.hyperlinkTooltip
  return typeof value === 'string' ? value : undefined
}

function parseHyperlinkRange(value: string): CellRange | undefined {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?$/i.exec(value.trim())
  if (!match) return undefined
  const startCol = columnIndex(match[1]!)
  const startRow = Number(match[2]) - 1
  const endCol = match[3] ? columnIndex(match[3]) : startCol
  const endRow = match[4] ? Number(match[4]) - 1 : startRow
  if (startCol == null || endCol == null || endRow < startRow || endCol < startCol) return undefined
  return { startRow, endRow, startCol, endCol }
}

function isRangeInsideSheet(range: CellRange, sheet: Pick<SpreadsheetSheet, 'rowCount' | 'columnCount'>): boolean {
  return range.endRow < (sheet.rowCount ?? 1_048_576) && range.endCol < (sheet.columnCount ?? 16_384)
}

function columnIndex(label: string): number | undefined {
  let index = 0
  for (const character of label.toUpperCase()) index = index * 26 + character.charCodeAt(0) - 64
  return index > 0 && index <= 16_384 ? index - 1 : undefined
}

function columnLabel(index: number): string {
  let label = ''
  for (let cursor = index; cursor >= 0; cursor = Math.floor(cursor / 26) - 1) label = String.fromCharCode(cursor % 26 + 65) + label
  return label
}

export function removeSheetCellHyperlink(sheet: SpreadsheetSheet, row: number, col: number, span?: SheetHyperlinkSpan | SheetPictureLinkSelection): void {
  assertHyperlinkPosition(sheet, row, col)
  const cell = sheet.cells[`${row}:${col}`]
  if (cell?.formula) throw new Error('公式单元格的链接请通过公式编辑。')
  if (span && 'pictureId' in span) {
    if (!cell) throw new Error('选中的图片已更改。')
    sheet.cells[`${row}:${col}`] = editSheetPictureLink(cell, span)
    return
  }
  if (!cell) return
  const metadata = { ...cell.metadata }
  delete metadata.hyperlinkTooltip
  if (span) {
    if (typeof cell.value !== 'string') throw new Error('局部超链接只能应用于单元格文字。')
    if (!cell.hyperlink && !sheetRichTextHyperlinks(cell.richText, cell.value).some(link => link.start < span.end && span.start < link.end)) return
    const next = editSheetRichTextHyperlink(cell.value, cell.richText, span, undefined, undefined,
      cell.hyperlink ? { target: cell.hyperlink, tooltip: readSheetHyperlinkTooltip(cell) } : undefined)
    const layered = editLayeredSheetLink(cell, metadata, span, next.value, next.runs)
    if (!layered) synchronizeSheetLinkBody(cell, metadata, cell.value, next.value, next.runs, span)
    sheet.cells[`${row}:${col}`] = { ...cell, hyperlink: null, richText: layered ?? next.runs, metadata: Object.keys(metadata).length ? metadata : undefined }
  } else if (clearSheetBodyLinks(metadata) || cell.hyperlink || cell.richText?.some(run => run.hyperlink)) {
    sheet.cells[`${row}:${col}`] = { ...cell, hyperlink: null,
      ...(cell.richText ? { richText: cell.richText.map(withoutSheetRichTextHyperlink) } : {}),
      metadata: Object.keys(metadata).length ? metadata : undefined }
  }
}

function assertHyperlinkPosition(sheet: Pick<SpreadsheetSheet, 'rowCount' | 'columnCount'>, row: number, col: number): void {
  if (!Number.isInteger(row) || !Number.isInteger(col) || row < 0 || col < 0
    || row >= (sheet.rowCount ?? 1_048_576) || col >= (sheet.columnCount ?? 16_384)) throw new Error('超链接目标单元格超出工作表范围。')
}
