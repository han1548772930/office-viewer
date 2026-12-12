import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import type { SheetCellNote } from '../../domain/sheet-cell-notes.ts'
import type { SheetCellThread } from '../../domain/sheet-cell-threads.ts'
import type { DrawCommand, RenderRect } from '../../rendering/contracts.ts'
import { sheetNoteSize } from '../../rendering/spreadsheet/note-layout.ts'
import { cellAddress } from '../../rendering/spreadsheet/layout.ts'
import { measureSpreadsheetText } from '../../rendering/spreadsheet/text-metrics.ts'
import { sheetTextGraphemes } from '../sheet-workbench/sheet-cell-text-layout.ts'
import { assertSheetPrintTask, numberSheetPrintPages, yieldSheetPrint, type SheetPrintPage, type SheetPrintPlan, type SheetPrintTaskOptions } from './sheet-print-layout.ts'
import { SheetPrintError } from './sheet-print-model.ts'

interface CommentInk { range: CellRange; commands: DrawCommand[] }
export type SheetPrintCommentPages = Map<string, CommentInk[]>
const font = '13px Arial', lineHeight = 14

/** Use the print header's text metrics and the sheet editor's grapheme boundaries. */
function* wrap(text: string, width: number) {
  for (const paragraph of text.split(/\r\n?|\n/u)) {
    if (measureSpreadsheetText(paragraph, font) <= width) { yield paragraph; continue }
    let line = '', advance = 0
    for (const glyph of sheetTextGraphemes(paragraph)) {
      const size = measureSpreadsheetText(glyph.text, font)
      if (line && advance + size > width) { yield line; advance = 0; line = '' }
      line += glyph.text; advance += size
    }
    yield line
  }
}
function textLine(text: string, clip: RenderRect, top: number): DrawCommand {
  return { kind: 'text', text, font, color: '#1f2937', x: clip.x, y: top + lineHeight / 2,
    baseline: 'middle', maxWidth: clip.width, clip }
}
function printable(page: SheetPrintPage): RenderRect {
  const { margin, size } = page
  return { x: margin.left, y: margin.top, width: size.w - margin.left - margin.right, height: size.h - margin.top - margin.bottom }
}
function* messages(item: SheetCellNote | SheetCellThread) {
  if ('root' in item) {
    yield { author: item.root.author.displayName, text: item.root.text }
    for (const reply of item.replies ?? []) yield { author: reply.author.displayName, text: reply.text }
  } else yield item
}

/** Called after authorization and font loading. Prepared comment text stays out of the public plan. */
export async function prepareSheetPrintComments(workbook: WorkbookModel, plan: SheetPrintPlan, task: SheetPrintTaskOptions,
  assertRead: (sheetId: string, range: CellRange) => void, reserve: (bytes: number) => void): Promise<SheetPrintCommentPages> {
  const pages: SheetPrintCommentPages = new Map(), appendices = new Map<SheetPrintPage, SheetPrintPage[]>()
  const bySheet = new Map<string, SheetPrintPage[]>()
  for (const page of plan.pages) {
    const mode = plan.settings.sheets?.[page.sheetId]?.cellComments
    if (mode !== 'asDisplayed' && mode !== 'atEnd') continue
    const group = bySheet.get(page.sheetId) ?? []
    group.push(page); bySheet.set(page.sheetId, group)
  }
  let total = plan.pages.length, work = 0
  for (const [sheetId, group] of bySheet) {
    const source = workbook.sheets.find(sheet => sheet.id === sheetId)!, { geometry } = plan.sheets.get(sheetId)!
    const atEnd = plan.settings.sheets?.[sheetId]?.cellComments === 'atEnd'
    const last = group[group.length - 1]!, body = printable(last), extra: SheetPrintPage[] = []
    const seen = new Set<SheetCellNote | SheetCellThread>()
    const items: (SheetCellNote | SheetCellThread)[] = []
    for (const note of source.cellNotes ?? []) if (atEnd || note.visible) items.push(note)
    if (atEnd) for (const thread of source.cellThreads ?? []) items.push(thread)
    if (!items.length) continue
    items.sort((a, b) => a.row - b.row || a.col - b.col)
    function firstRow(row: number) {
      let start = 0, end = items.length
      while (start < end) { const mid = Math.floor((start + end) / 2); if (items[mid]!.row < row) start = mid + 1; else end = mid }
      return start
    }
    const add = (page: SheetPrintPage, range: CellRange): DrawCommand[] => {
      reserve(256)
      const ink = pages.get(page.id) ?? [], commands: DrawCommand[] = []
      ink.push({ range, commands }); pages.set(page.id, ink)
      return commands
    }
    let y = body.y, appendix: SheetPrintPage | undefined
    for (const page of group) {
      assertSheetPrintTask(task)
      for (const fragment of page.fragments) {
        const { range, rect, sourceX, sourceY } = fragment
        for (let index = firstRow(range.startRow); index < items.length; index++) {
          const item = items[index]!
          if (item.row > range.endRow) break
          if (++work % 512 === 0) await yieldSheetPrint(task)
          if (item.col < range.startCol || item.col > range.endCol || seen.has(item)) continue
          const merge = geometry.mergeAt(item.row, item.col)
          const cell = { startRow: merge?.startRow ?? item.row, endRow: merge?.endRow ?? item.row,
            startCol: merge?.startColumn ?? item.col, endCol: merge?.endColumn ?? item.col }
          const top = geometry.rows.offset(cell.startRow), right = geometry.columns.offset(cell.endCol + 1)
          if (geometry.rows.offset(cell.endRow + 1) <= top || geometry.columns.offset(cell.startCol) >= right) continue
          assertRead(sheetId, cell)
          if (atEnd) {
            seen.add(item)
            for (const message of messages(item)) {
              const address = cellAddress(item.row, item.col)
              const heading = message.author ? `${address}  ${message.author}` : address
              let commands: DrawCommand[] | undefined
              for (const text of wrap(`${heading}\n${message.text}`, body.width)) {
                if (++work % 256 === 0) await yieldSheetPrint(task)
                if (!appendix || y + lineHeight > body.y + body.height) {
                  if (body.height < lineHeight || body.width <= 0) throw new SheetPrintError('SHEET_PRINT_PAGE_SIZE', '页边距没有留下批注正文空间。')
                  if (++total > (task.maxPages ?? 10000)) throw new SheetPrintError('SHEET_PRINT_LIMIT', '批注页超出打印页数预算。')
                  appendix = { ...last, id: `${last.id}:comments:${extra.length}`, fragments: [] }
                  extra.push(appendix); y = body.y; commands = undefined
                }
                commands ??= add(appendix, cell)
                reserve(512 + text.length * 2)
                commands.push(textLine(text, body, y)); y += lineHeight
              }
              y += lineHeight
            }
          } else if (!('root' in item)) {
            // Repeat headers are separate visible fragments. A split cell owns just one upper-right anchor.
            const x = rect.x + (right - sourceX) * page.scale, rowY = rect.y + (top - sourceY) * page.scale
            if (x <= rect.x || x > rect.x + rect.width + 1e-6 || rowY < rect.y || rowY >= rect.y + rect.height) continue
            const size = sheetNoteSize(geometry, item.anchor, task.defaultNoteSize)
            const width = Math.min(size.width, body.width), height = Math.min(size.height, body.height)
            if (body.width <= 16 || body.height < lineHeight + 16) throw new SheetPrintError('SHEET_PRINT_PAGE_SIZE', '页边距没有留下批注预览空间。')
            const box = { x: Math.min(x, body.x + body.width - width), y: Math.min(rowY, body.y + body.height - height), width, height }
            const clip = { x: box.x + 8, y: box.y + 8, width: width - 16, height: height - 16 }
            const commands = add(page, cell)
            reserve(512)
            commands.push({ kind: 'rect', ...box, fill: '#ffffff', stroke: '#d6d8db', strokeWidth: 1 })
            if (clip.width <= 0 || clip.height <= 0) continue
            let line = clip.y
            for (const text of wrap(item.text, clip.width)) {
              if (line >= clip.y + clip.height) break
              reserve(512 + text.length * 2)
              commands.push(textLine(text, clip, line)); line += lineHeight
            }
          }
        }
      }
    }
    if (extra.length) appendices.set(last, extra)
  }
  if (appendices.size) {
    plan.pages = plan.pages.flatMap(page => [page, ...(appendices.get(page) ?? [])])
    numberSheetPrintPages(plan.pages, plan.settings)
  }
  assertSheetPrintTask(task)
  return pages
}
