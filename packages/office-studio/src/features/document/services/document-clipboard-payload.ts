import type { DocumentBlock } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { assertDocumentBookmarks, assertDocumentBookmarkParagraphRange, documentBookmarkMetadataPatch, type DocumentBookmark } from '../model/document-bookmark-anchors'
import { documentTextFieldParagraphs, documentTextFieldRanges } from '../model/document-text-fields'
import { documentBlockChildContainers, validateDocumentStructuredBlock } from '../model/document-structural-blocks'
import { sanitizeDocumentClipboardSources } from './document-clipboard-source'
import { isDocumentCellTextDirection, tableForBlock, type DocumentRun } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import { documentImageAtom } from '../images/document-image-atom'
import { normalizeDocumentImage } from '../images/document-image-model'

export const DOCUMENT_RICH_CLIPBOARD_ATTRIBUTE = 'data-office-document-content'
const MAXIMUM_CLIPBOARD_JSON = 32 * 1024 * 1024
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const blockTypes = new Set(['paragraph', 'heading', 'bullet', 'numbered', 'checklist', 'table', 'image', 'quote', 'callout', 'code', 'columns', 'divider', 'pageBreak', 'columnBreak', 'sectionBreak'])
const identity = (value: unknown) => typeof value === 'string' && !!value && value.trim() === value && value.length <= 4096

function assertJson(value: unknown): void {
  let nodes = 0
  const ancestors = new Set<object>()
  const visit = (entry: unknown, depth: number) => {
    if (++nodes > 2_000_000 || depth > 64) throw new RangeError('Office 剪贴板属性超过结构预算。')
    if (entry === undefined || entry === null || typeof entry === 'string' || typeof entry === 'boolean') return
    if (typeof entry === 'number' && Number.isFinite(entry)) return
    if (!entry || typeof entry !== 'object' || ancestors.has(entry)) throw new TypeError('Office 剪贴板只能包含可保存的 JSON 数据。')
    const prototype = Object.getPrototypeOf(entry)
    if (!Array.isArray(entry) && prototype !== Object.prototype && prototype !== null) throw new TypeError('Office 剪贴板不能携带浏览器或类实例。')
    ancestors.add(entry)
    for (const child of Object.values(entry)) visit(child, depth + 1)
    ancestors.delete(entry)
  }
  visit(value, 0)
}

function assertClipboardCellText(style: unknown): void {
  if (!record(style) || style.textDirection !== undefined && !isDocumentCellTextDirection(style.textDirection)) {
    throw new TypeError('Office 剪贴板单元格文字方向无效。')
  }
  for (const key of ['tcHideMark', 'tcFitText', 'noWrap']) {
    if (style[key] !== undefined && typeof style[key] !== 'boolean') throw new TypeError('Office 剪贴板单元格文字开关无效。')
  }
}

function assertRunStyle(value: Record<string, unknown>): void {
  for (const key of ['bold', 'italic', 'underline', 'strike']) if (typeof value[key] !== 'boolean') throw new TypeError('Office 剪贴板字符强调须为布尔值。')
  for (const key of ['fontFamily', 'eastAsiaFontFamily']) if ((key === 'fontFamily' || value[key] !== undefined)
    && (typeof value[key] !== 'string' || !String(value[key]).trim() || String(value[key]).includes('\0') || String(value[key]).length > 4096)) throw new TypeError('Office 剪贴板字体名称无效。')
  if (Number(value.fontSize) > 4096 || value.verticalAlign !== undefined && !['baseline', 'subscript', 'superscript'].includes(String(value.verticalAlign))
    || value.highlight !== undefined && typeof value.highlight !== 'string' || String(value.color).length > 256
    || value.href !== undefined && String(value.href).length > 1024 * 1024) throw new TypeError('Office 剪贴板字号、颜色或链接属性无效。')
}

function assertParagraphStyle(style: Record<string, unknown>): void {
  if (!['left', 'center', 'right', 'justify'].includes(String(style.align))) throw new TypeError('Office 剪贴板段落对齐方式无效。')
  for (const key of ['indent', 'lineHeight', 'spaceBefore', 'spaceAfter', 'indentStart', 'indentEnd', 'indentFirstLine', 'hanging']) {
    const value = style[key]
    if (['indent', 'lineHeight', 'spaceBefore', 'spaceAfter'].includes(key) || value !== undefined) {
      if (typeof value !== 'number' || !Number.isFinite(value) || Math.abs(value) > 1_000_000
        || key === 'lineHeight' && value <= 0 || ['spaceBefore', 'spaceAfter'].includes(key) && value < 0) throw new TypeError('Office 剪贴板段落度量无效。')
    }
  }
  for (const key of ['wordWrap', 'snapToGrid', 'keepLines', 'keepNext', 'widowControl', 'pageBreakBefore']) if (style[key] !== undefined && typeof style[key] !== 'boolean') throw new TypeError('Office 剪贴板段落开关无效。')
  if (style.spacingRule !== undefined && !['auto', 'atLeast', 'exact'].includes(String(style.spacingRule))) throw new TypeError('Office 剪贴板段落行距规则无效。')
}

export function assertDocumentRichClipboardBlocks(value: unknown): asserts value is DocumentBlock[] {
  if (!Array.isArray(value) || !value.length) throw new TypeError('Office 剪贴板缺少真实文档块。')
  let count = 0, textLength = 0
  const ids = new Set<string>(), runs = new Set<string>()
  const visit = (blocks: unknown[], depth: number) => {
    if (depth > 64) throw new RangeError('Office 剪贴板嵌套超过预算。')
    for (const candidate of blocks) {
      if (!record(candidate) || !identity(candidate.id) || ids.has(String(candidate.id)) || !blockTypes.has(String(candidate.type))
        || !Number.isSafeInteger(candidate.level) || !record(candidate.metadata) || !record(candidate.style) || !Array.isArray(candidate.runs)) throw new TypeError('Office 剪贴板块的身份、样式或类型无效。')
      ids.add(String(candidate.id))
      assertParagraphStyle(candidate.style)
      if (++count > 250_000) throw new RangeError('Office 剪贴板块数量超过预算。')
      for (const run of candidate.runs) {
        if (!record(run) || !identity(run.id) || runs.has(String(run.id)) || typeof run.text !== 'string'
          || typeof run.fontFamily !== 'string' || typeof run.fontSize !== 'number' || !Number.isFinite(run.fontSize) || run.fontSize <= 0
          || typeof run.color !== 'string' || run.href !== undefined && typeof run.href !== 'string'
          || run.metadata !== undefined && !record(run.metadata)) throw new TypeError('Office 剪贴板文字身份或格式无效。')
        runs.add(String(run.id)); textLength += run.text.length
        assertRunStyle(run)
        const atom = documentImageAtom(run as unknown as DocumentRun)
        if (run.metadata && Reflect.get(run.metadata, 'imageAtom') !== undefined && !atom) throw new TypeError('Office 剪贴板图片原子无效。')
        if (atom) normalizeDocumentImage(atom.image)
        if (textLength > 16 * 1024 * 1024) throw new RangeError('Office 剪贴板文字超过预算。')
      }
      validateDocumentStructuredBlock(candidate as unknown as DocumentBlock)
      const table = tableForBlock(candidate as unknown as DocumentBlock)
      if (table) for (const { cell } of documentTableGrid(table).anchors) {
        assertClipboardCellText(cell.style)
        for (const part of cell.mergeOrigin?.cells ?? []) {
          if (part.appearance !== undefined) assertClipboardCellText(part.appearance)
        }
      }
      for (const children of documentBlockChildContainers(candidate as unknown as DocumentBlock)) visit(children, depth + 1)
    }
  }
  visit(value, 0)
  documentTextFieldRanges({ blocks: value })
}

/** This bounded local HTML extension retains model identities and field/range
 * source data. External applications continue to receive the visible HTML. */
export function documentRichClipboardHtml(html: string, blocks: readonly DocumentBlock[], bookmarks: readonly DocumentBookmark[] = []): string {
  const copies = cloneModel([...blocks])
  sanitizeDocumentClipboardSources(copies)
  for (const block of copies) { delete block.metadata.documentClipboardBookmarks; delete block.metadata.documentPasteBookmarks }
  assertJson({ blocks: copies, bookmarks }); assertDocumentRichClipboardBlocks(copies); assertDocumentBookmarks(bookmarks)
  const paragraphs = documentTextFieldParagraphs({ blocks: copies })
  for (const bookmark of bookmarks) assertDocumentBookmarkParagraphRange(bookmark, paragraphs)
  const json = JSON.stringify({ version: 1, blocks: copies, bookmarks })
  if (json.length > MAXIMUM_CLIPBOARD_JSON) throw new RangeError('Office 剪贴板来源超过预算。')
  const attribute = json.replace(/[&<>"']/g, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[character]!)
  return `<div ${DOCUMENT_RICH_CLIPBOARD_ATTRIBUTE}="${attribute}">${html}</div>`
}

export function readDocumentRichClipboardPayload(json: string): DocumentBlock[] {
  if (typeof json !== 'string' || json.length > MAXIMUM_CLIPBOARD_JSON) throw new RangeError('Office 剪贴板来源超过预算。')
  const value: unknown = JSON.parse(json)
  if (!record(value) || value.version !== 1) throw new TypeError('Office 剪贴板协议版本无效。')
  assertJson(value); assertDocumentRichClipboardBlocks(value.blocks); assertDocumentBookmarks(value.bookmarks)
  const paragraphs = documentTextFieldParagraphs({ blocks: value.blocks })
  for (const bookmark of value.bookmarks) {
    if (bookmark.host !== undefined) throw new TypeError('Office 剪贴板书签必须使用副本的局部内容区。')
    assertDocumentBookmarkParagraphRange(bookmark, paragraphs)
  }
  const blocks = cloneModel(value.blocks)
  if (value.bookmarks.length) blocks[0]!.metadata.documentClipboardBookmarks = documentBookmarkMetadataPatch(value.bookmarks)
  return blocks
}
