import { deleteDocumentTableColumns, deleteDocumentTableRows } from '../model/document-table-row-structure'
import type { DocumentBlock, DocumentModel, DocumentParagraphStyle } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import type { DocumentCommand } from '../commands/document-commands'
import { blocksFromHtml, createParagraph, createRun, documentHtml, findDocumentBlock, imageForBlock, orderedSelection, runText, sameTarget, selectionCollapsed, sliceRuns, tableForBlock, textTargets, type DocumentRun, type DocumentSelection, type DocumentTableViewSelection, type RunPatch } from '../model/document-model'
import { documentTableCellsInRange, documentTableGrid } from '../model/document-table-grid'
import { resolveDocumentTableViewSelection } from '../model/document-table-selection'
import { materializeDocumentTablePasteSlots } from '../model/document-table-merge-origin'
import { documentTableCellBorders, documentTableCellFill, documentTableCellMargin } from '../model/document-table-style'
import { documentTableClipboardMatrix, documentTableValuesFromTsv, documentTableValuesToTsv } from '../model/document-table-text'
import { documentTableCellContentContainers } from '../model/document-table-continuations'
import { documentImageAtom, setDocumentImageAtom } from '../images/document-image-atom'
import { documentBlockChildContainers } from '../model/document-structural-blocks'
import { permissionTargetsForImage, permissionTargetsForSelection, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { projectDocumentClipboardTextRanges, type DocumentClipboardTextSlice } from './document-clipboard-ranges'
import { documentRichClipboardHtml } from './document-clipboard-payload'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { projectDocumentClipboardTokenSources } from './document-clipboard-source'
import { documentDrawingClipboardData, documentDrawingClipboardPermissions } from './document-drawing-clipboard'
import { documentEmbeddedTextSelection } from './document-embedded-edits'
import { projectDocumentClipboardEmbeds } from './document-embedded-copy'

export interface DocumentClipboardData { text: string; html?: string; files?: File[]; imageBlocks?: DocumentBlock[] }

export function isDocumentClipboardImageType(type: string): boolean {
  return /^image\/(?:png|jpeg|webp|bmp|x-ms-bmp)$/i.test(type)
}
export function documentShapeClipboardPermissions(model:DocumentModel,shapeId:string,context:DocumentPermissionContext):{copy:boolean;cut:boolean}{
  return documentDrawingClipboardPermissions(model, [{ kind: 'shape', id: shapeId }], context)
}
export function documentShapeClipboardData(model:DocumentModel,shapeId:string):DocumentClipboardData{
  return documentDrawingClipboardData(model, [{ kind: 'shape', id: shapeId }])
}
export const DOCUMENT_PASTE_OPTIONS = [
  { value: 'source', label: '保留源格式' }, { value: 'destination', label: '匹配目标格式' }, { value: 'text', label: '仅保留文本' },
] as const
export type DocumentPasteMode = typeof DOCUMENT_PASTE_OPTIONS[number]['value']
export interface DocumentPasteDestinationStyle {
  paragraphStyle: DocumentParagraphStyle
  textStyle: RunPatch
}
export interface DocumentClipboardReader {
  readText(): Promise<string>
  read?(): Promise<readonly Pick<ClipboardItem, 'types' | 'getType'>[]>
}
export interface DocumentClipboardWriter {
  writeText(text: string): Promise<void>
  write?(items: ClipboardItem[]): Promise<void>
}

function clipboardRunText(runs: readonly DocumentRun[]): string {
  return runs.map(run => documentImageAtom(run)?.image.alt ?? run.text).join('')
}

export function documentClipboardPermissions(model: DocumentModel, selection: DocumentSelection, context: DocumentPermissionContext, imageIds: readonly string[] = [], hostEditable = true): { copy: boolean; cut: boolean } {
  if (!imageIds.length && selectionCollapsed(selection)) return { copy: false, cut: false }
  const targets = imageIds.length ? imageIds.flatMap(id => permissionTargetsForImage(model, id)) : permissionTargetsForSelection(model, selection)
  const rules = model.permissionRules ?? []
  const copy = resolveDocumentPermission(rules, context, 'copy', targets).allowed && resolveDocumentPermission(rules, context, 'view', targets).allowed
  return { copy, cut: copy && hostEditable && resolveDocumentPermission(rules, context, 'edit', targets).allowed }
}

/** Selected atom runs travel with their real IMG payload and paragraph formatting. */
export function documentSelectionClipboardData(model: DocumentModel, selection: DocumentSelection, imageIds: readonly string[] = []): DocumentClipboardData {
  if (imageIds.length) return documentImagesClipboardData(model, imageIds)
  if (selection.tableSelection) return documentTableClipboardData(model, selection.tableSelection)
  selection = documentEmbeddedTextSelection(model, selection)
  const { start, end } = orderedSelection(model, selection), targets = textTargets(model)
  const first = targets.findIndex(target => sameTarget(target, start)), last = targets.findIndex(target => sameTarget(target, end))
  if (first < 0 || last < first) throw new RangeError('复制选区的文字宿主已不存在。')
  const slices: DocumentClipboardTextSlice[] = []
  const selected = targets.slice(first, last + 1).map(target => {
    // The trailing paragraph boundary belongs to the selection. Its contents and styles do not.
    const block = findDocumentBlock(model, target.cellBlockId ?? target.blockId)
    if (!block) throw new RangeError('复制选区的段落已不存在。')
    if (first !== last && sameTarget(target, end) && end.offset === 0) {
      const copy = createParagraph(); slices.push({ source: block, copy, start: 0, end: 0 }); return copy
    }
    const from = sameTarget(target, start) ? start.offset : 0, to = sameTarget(target, end) ? end.offset : runText(block.runs).length
    const copied = { ...cloneModel(block), runs: cloneModel(sliceRuns(block.runs, from, sameTarget(target, end) ? to : Number.POSITIVE_INFINITY)) }
    delete copied.metadata.html
    const code = copied.metadata.codeBlock
    if (code && typeof code === 'object' && 'source' in code) copied.metadata.codeBlock = { ...code, source: runText(copied.runs) }
    slices.push({ source: block, copy: copied, start: from, end: to,
      ...(sameTarget(target, end) ? {} : { endNoteReferenceCount: documentNoteReferenceOffsets(block.runs).length }) })
    return copied
  })
  return documentClipboardTextSlices(model, slices, selected)
}

/** Keep a single rich payload so projected bookmark and embedding IDs stay unique. */
export function documentListClipboardData(model: DocumentModel, ranges: readonly DocumentSelection[], context: DocumentPermissionContext): DocumentClipboardData {
  if (!ranges.length) throw new RangeError('请选择列表文本。')
  const targets = textTargets(model)
  let cursor = 0
  const slices = ranges.map(({ anchor, focus, tableSelection }) => {
    while (cursor < targets.length && !sameTarget(targets[cursor]!, anchor)) cursor++
    const target = targets[cursor++]
    const source = target && findDocumentBlock(model, target.cellBlockId ?? target.blockId)
    if (tableSelection || !source || !sameTarget(anchor, focus) || anchor.offset !== 0 || focus.offset !== runText(source.runs).length)
      throw new RangeError('列表复制范围已失效。')
    const permissions = permissionTargetsForSelection(model, { anchor, focus })
    for (const action of ['view', 'copy'] as const) {
      if (!resolveDocumentPermission(model.permissionRules ?? [], context, action, permissions).allowed) throw new RangeError('此列表选区不允许复制。')
    }
    const copy = cloneModel(source)
    delete copy.metadata.html
    return { source, copy, start: 0, end: focus.offset }
  })
  return documentClipboardTextSlices(model, slices, slices.map(slice => slice.copy))
}
function documentClipboardTextSlices(model: DocumentModel, slices: DocumentClipboardTextSlice[], selected: DocumentBlock[]): DocumentClipboardData {
  const bookmarks = projectDocumentClipboardTextRanges(model, slices)
  projectDocumentClipboardTokenSources(model, slices)
  projectDocumentClipboardEmbeds(model, selected)
  return { text: selected.map(block => clipboardRunText(block.runs)).join('\n'),
    html: documentRichClipboardHtml(documentHtml({ ...model, blocks: selected }), selected, bookmarks) }
}

export function documentImageClipboardData(model: DocumentModel, imageId: string): DocumentClipboardData {
  return documentImagesClipboardData(model, [imageId])
}
export function documentImagesClipboardData(model: DocumentModel, imageIds: readonly string[]): DocumentClipboardData {
  if (!Array.isArray(imageIds) || !imageIds.length || imageIds.length > 1000 || new Set(imageIds).size !== imageIds.length) throw new TypeError('复制的图片选择无效。')
  return documentDrawingClipboardData(model, imageIds.map(id => ({ kind: 'image', id })))
}

/** Crop compact anchors while materializing effective formatting at the new clipboard edges. */
export function documentTableClipboardData(model: DocumentModel, selection: DocumentTableViewSelection): DocumentClipboardData {
  const view = resolveDocumentTableViewSelection(model, selection), block = findDocumentBlock(model, view.tableId)!
  const table = tableForBlock(block)!, grid = documentTableGrid(table), range = view.range
  const copied = cloneModel(block), cropped = tableForBlock(copied)!
  for (const owner of documentTableCellsInRange(grid, range)) {
    const cell = cropped.rows[owner.row]!.cells[owner.cellIndex]!
    materializeDocumentTablePasteSlots(grid, { ...owner, cell })
    delete cell.style.marginSides
    cell.style = { ...cell.style, fill: documentTableCellFill(table, owner.cell),
      margin: documentTableCellMargin(table, owner.cell, owner.row), borders: documentTableCellBorders(grid, owner) }
  }
  // Remove trailing edges first so leading coordinates still refer to the original grid.
  if (range.endRow + 1 < grid.rowCount) deleteDocumentTableRows(cropped, documentTableGrid(cropped), range.endRow + 1, grid.rowCount - 1)
  if (range.startRow > 0) deleteDocumentTableRows(cropped, documentTableGrid(cropped), 0, range.startRow - 1)
  if (range.endColumn + 1 < grid.columnCount) deleteDocumentTableColumns(cropped, documentTableGrid(cropped), range.endColumn + 1, grid.columnCount - 1)
  if (range.startColumn > 0) deleteDocumentTableColumns(cropped, documentTableGrid(cropped), 0, range.startColumn - 1)
  cropped.columnWidths ??= []
  const width = cropped.columnWidths.length ? cropped.columnWidths.reduce((sum, value) => sum + value, 0)
    : table.style?.width ? table.style.width * (range.endColumn - range.startColumn + 1) / grid.columnCount : undefined
  cropped.style = { ...cropped.style, align: 'left', indent: 0, offsetY: 0, ...(width === undefined ? {} : { width }) }
  delete copied.metadata.html
  documentTableGrid(cropped)
  const paragraphs = new Map<string, DocumentBlock>()
  const collect = (blocks: DocumentBlock[]) => { for (const block of blocks) { paragraphs.set(block.id, block); for (const content of documentBlockChildContainers(block)) collect(content) } }
  collect([copied])
  const slices = textTargets({ ...model, blocks: [copied] }).flatMap<DocumentClipboardTextSlice>(target => {
    const id = target.cellBlockId ?? target.blockId, copy = paragraphs.get(id)!, source = findDocumentBlock(model, id)
    // A newly independent blank continuation has no source annotations to copy.
    if (!source) return []
    return { source, copy, start: 0, end: runText(source.runs).length, startNoteReferenceCount: 0, endNoteReferenceCount: documentNoteReferenceOffsets(source.runs).length }
  })
  const bookmarks = projectDocumentClipboardTextRanges(model, slices)
  projectDocumentClipboardTokenSources(model, slices)
  projectDocumentClipboardEmbeds(model, [copied])
  return { text: documentTableValuesToTsv(documentTableClipboardMatrix(cropped, blockPlainText)),
    html: documentRichClipboardHtml(documentHtml({ ...model, blocks: [copied] }), [copied], bookmarks) }
}

/** Return whether the rich payload was written; callers can preserve a cut when only text succeeded. */
export async function writeDocumentClipboard(clipboard: DocumentClipboardWriter, data: DocumentClipboardData): Promise<boolean> {
  if (data.html && clipboard.write && typeof ClipboardItem === 'function') {
    try {
      await clipboard.write([new ClipboardItem({ 'text/html': new Blob([data.html], { type: 'text/html' }),
        'text/plain': new Blob([data.text], { type: 'text/plain' }) })])
      return true
    } catch {
      // writeText has a separate browser capability and still provides a real copy.
    }
  }
  await clipboard.writeText(data.text)
  return !data.html
}

/** Create the MIME promises during the user event, before portable file reads
 * yield. A rich-write failure preserves the source of a pending cut. */
export async function writeDocumentClipboardPending(clipboard: DocumentClipboardWriter, pending: Promise<DocumentClipboardData>,
  options: { signal?: AbortSignal; current(): boolean }): Promise<boolean> {
  void pending.catch(() => {})
  const current = () => !options.signal?.aborted && options.current()
  if (!current()) return false
  if (clipboard.write && typeof ClipboardItem === 'function') {
    const blob = (type: 'text/plain' | 'text/html') => pending.then(data => {
      if (!current()) throw new DOMException('剪贴板任务已取消。', 'AbortError')
      return new Blob([type === 'text/html' ? data.html ?? '' : data.text], { type })
    })
    const plain = blob('text/plain'), html = blob('text/html')
    void plain.catch(() => {}); void html.catch(() => {})
    try {
      await clipboard.write([new ClipboardItem({ 'text/plain': plain, 'text/html': html })])
      return current()
    } catch (error) {
      if (!current()) return false
      const data = await pending
      if (!current()) return false
      if (!clipboard.writeText) throw error
      await clipboard.writeText(data.text)
      return current() && !data.html
    }
  }
  const data = await pending
  if (!current()) return false
  await clipboard.writeText(data.text)
  return current() && !data.html
}

/** Preserve HTML at the clipboard boundary; commands receive real runs and blocks. */
export function documentPasteCommand(data: DocumentClipboardData, plainText = false): DocumentCommand | undefined {
  if (plainText && data.text) return { id: 'doc.command.insert-text', text: data.text }
  const blocks = data.html ? blocksFromHtml(data.html) : []
  if (!plainText && (blocks.length || data.imageBlocks?.length)) {
    return { id: 'doc.command.paste-blocks', blocks: [...blocks, ...(data.imageBlocks ?? [])] }
  }
  const text = data.text || (blocks.length ? blocks.map(blockPlainText).join('\n') : '')
  return text ? { id: 'doc.command.insert-text', text } : undefined
}

/** Plain and rich clipboard data use the same logical destination origin. */
export function documentTablePasteCommand(model: DocumentModel, selection: DocumentSelection, data: DocumentClipboardData, plainText = false,
  mode: 'source' | 'destination' = 'source'): DocumentCommand | undefined {
  const view = selection.tableSelection
  if (!view) return documentPasteCommand(data, plainText)
  if ((data.html || data.imageBlocks?.length) && !plainText) {
    const command = documentPasteCommand(data)
    if (command?.id === 'doc.command.paste-blocks') return { ...command, tablePasteMode: mode }
  }
  if (plainText && !data.html && !data.text && data.imageBlocks?.length) return { id: 'doc.command.paste-blocks', blocks: [] }
  const text = documentClipboardPlainText(data.html && (plainText || !data.text) ? blocksFromHtml(data.html) : [], data.text)
  const values = documentTableValuesFromTsv(text)
  if (!values) return undefined
  const block = findDocumentBlock(model, view.tableId), table = block && tableForBlock(block)
  if (!table) throw new RangeError('表格粘贴目标已不存在')
  const grid = documentTableGrid(table), { startRow, startColumn } = view.range
  const clipped = values.slice(0, grid.rowCount - startRow).map(row => row.slice(0, grid.columnCount - startColumn))
  const columns = clipped.reduce((maximum, row) => Math.max(maximum, row.length), 0)
  if (!clipped.length || !columns) return undefined
  const range = { startRow, startColumn, endRow: startRow + clipped.length - 1, endColumn: startColumn + columns - 1 }
  return { id: 'doc.command.table-set-range-text', tableId: view.tableId, range, mode: 'matrix', values: clipped }
}

/** Build a paste command from the clipboard without mutating its source blocks or HTML model. */
export function documentPasteSpecialCommand(
  data: DocumentClipboardData,
  mode: DocumentPasteMode,
  destinationStyle?: DocumentPasteDestinationStyle,
): DocumentCommand | undefined {
  if (mode === 'source') return documentPasteCommand(data)

  const sourceBlocks = data.html ? blocksFromHtml(data.html) : []
  if (mode === 'text' && !data.html && !data.text && data.imageBlocks?.length) return { id: 'doc.command.paste-blocks', blocks: [] }
  if (mode === 'destination' && data.imageBlocks) sourceBlocks.push(...data.imageBlocks)
  const blocks = applyDocumentPasteMode(sourceBlocks.length ? sourceBlocks : paragraphsFromPlainText(data.text), mode, destinationStyle, data.text)
  return blocks.length ? { id: 'doc.command.paste-blocks', blocks } : undefined
}

export function applyDocumentPasteMode(
  sourceBlocks: readonly DocumentBlock[],
  mode: Exclude<DocumentPasteMode, 'source'>,
  destinationStyle?: DocumentPasteDestinationStyle,
  plainText = '',
): DocumentBlock[] {
  if (mode === 'text') {
    const text = documentClipboardPlainText(sourceBlocks, plainText)
    const blocks = text ? paragraphsFromPlainText(text) : []
    if (destinationStyle) applyDocumentPasteDestinationStyle(blocks, destinationStyle, false)
    return blocks
  }

  if (!destinationStyle) throw new TypeError('Destination formatting requires the current target paragraph and text style.')
  if (!sourceBlocks.length) return []
  const copiedBlocks = structuredClone([...sourceBlocks])
  applyDocumentPasteDestinationStyle(copiedBlocks, destinationStyle)
  return copiedBlocks
}

/** Browsers without HTML clipboard reads still support a real plain-text paste. */
export async function readDocumentClipboard(clipboard: DocumentClipboardReader, plainText = false): Promise<DocumentClipboardData> {
  if (!plainText && clipboard.read) {
    try {
      const items = await clipboard.read()
      const data: DocumentClipboardData = { text: '' }
      for (const item of items) {
        if (item.types.includes('text/html') && data.html === undefined) data.html = await (await item.getType('text/html')).text()
        if (item.types.includes('text/plain') && !data.text) data.text = await (await item.getType('text/plain')).text()
        const imageType = item.types.find(isDocumentClipboardImageType)
        if (imageType) {
          const blob = await item.getType(imageType)
          const files = data.files ??= []
          files.push(new File([blob], `pasted_image.${imageType.split('/')[1]}`, { type: imageType }))
        }
      }
      if (data.html || data.text || data.files?.length) return data
    } catch {
      // Permission and browser support differ for read() and readText(); try the text contract too.
    }
  }
  return { text: await clipboard.readText() }
}

function documentClipboardPlainText(blocks: readonly DocumentBlock[], plainText: string): string {
  return plainText && !blocks.some(block => tableForBlock(block)) ? plainText : blocks.map(blockPlainText).join('\n')
}

function blockPlainText(block: DocumentBlock): string {
  return clipboardBlockPlainText(block, 0)
}

function clipboardBlockPlainText(block: DocumentBlock, depth: number): string {
  if (depth > 64) throw new RangeError('剪贴板内容嵌套超过预算。')
  const table = tableForBlock(block)
  if (table) return documentTableValuesToTsv(documentTableClipboardMatrix(table, child => clipboardBlockPlainText(child, depth + 1)))
  const children = documentBlockChildContainers(block)
  return children.length ? children.flat().map(child => clipboardBlockPlainText(child, depth + 1)).join('\n')
    : imageForBlock(block)?.alt ?? clipboardRunText(block.runs)
}

function paragraphsFromPlainText(text: string): DocumentBlock[] {
  if (!text) return []
  return text.replace(/\r\n?/g, '\n').split('\n').map(line => createParagraph(line))
}

export function applyDocumentPasteDestinationStyle(blocks: DocumentBlock[], destination: DocumentPasteDestinationStyle, preserveSourceEmphasis = true): void {
  const { href: _destinationLink, metadata: _destinationMetadata, ...appearance } = destination.textStyle
  for (const block of blocks) {
    const table = tableForBlock(block)
    if (table) {
      for (const row of table.rows) {
        for (const cell of row.cells) for (const content of documentTableCellContentContainers(cell)) applyDocumentPasteDestinationStyle(content, destination, preserveSourceEmphasis)
      }
      continue
    }
    if (['image', 'divider', 'pageBreak', 'columnBreak', 'sectionBreak'].includes(block.type)) continue

    const sourceType = block.type
    block.type = sourceType === 'heading' ? 'paragraph' : sourceType
    if (sourceType === 'heading') block.level = 0
    block.style = { ...destination.paragraphStyle }
    delete block.metadata.namedStyleType
    block.runs = block.runs.map((sourceRun: DocumentRun) => {
      const overrides: RunPatch = preserveSourceEmphasis ? {
        bold: sourceRun.bold,
        italic: sourceRun.italic,
        underline: sourceRun.underline,
        strike: sourceRun.strike,
        ...(sourceRun.verticalAlign === undefined ? {} : { verticalAlign: sourceRun.verticalAlign }),
      } : {}
      const copied = createRun(sourceRun.text, { ...appearance, ...overrides,
        ...(preserveSourceEmphasis && sourceRun.href ? { href: sourceRun.href } : {}),
        ...(preserveSourceEmphasis && sourceRun.metadata ? { metadata: sourceRun.metadata } : {}),
      })
      const image = documentImageAtom(sourceRun)
      if (image) setDocumentImageAtom(copied, image.imageId, cloneModel(image.image))
      return copied
    })
  }
}
