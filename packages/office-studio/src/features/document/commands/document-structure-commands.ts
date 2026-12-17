import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentCalloutConfig, DocumentCodeConfig, DocumentColumnGroup, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { clampPoint, selectionCollapsed, collapsedSelection, createParagraph, documentBlockAncestry, documentId, findDocumentBlock,
  findDocumentBlockContainer, orderedSelection, runText, runsForTarget, textTargets, applyRunPatch, documentRunFormatPatch, type DocumentPoint, type DocumentSelection } from '../model/document-model'
import { defaultDocumentCalloutColors, defaultDocumentCalloutConfig, defaultDocumentCodeConfig, documentBlockChildContainers, isDocumentStructuredBlock,
  isDocumentTextBlock, validateDocumentCalloutConfig, validateDocumentCodeConfig, validateDocumentColumnGroup,
  visitDocumentBlocks, DOCUMENT_COLUMN_GROUP_MIN_COLUMNS, DOCUMENT_COLUMN_GROUP_MAX_COLUMNS, type DocumentDecoratedBlockType } from '../model/document-structural-blocks'
import { documentColumnCountValid, missingDocumentColumnId, normalizedDocumentColumnGap, normalizedDocumentColumnRatio, reserveDocumentColumnId } from '../model/document-column-normalization'
import { documentBlockMoveAllowed, documentBlockMoveEntries, documentMovedBlockSelection, type DocumentMoveBlockCommand } from '../model/document-block-move'
import { documentDefaultStyle } from '../model/document-default-style'
import { validateDocumentStoryBlocks } from '../model/document-story-blocks'
import { reconcileDocumentContentControlBlockEdits } from '../model/content-control-block-edits'
import { resolveDocumentContentControlBlocks } from '../model/content-control-block-range'
import { validateDocumentContentControlRanges } from '../services/content-controls'
import { assertDocumentParagraphPaginationChangesEditable, assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import { removeDeletedDocumentRepeatingNoteScopes } from '../services/repeating-content-control-copy'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForChangedBlocks, type DocumentPermissionContext } from '../permissions/document-permissions'
import { updateDocumentStructuredCodeBlock } from '../services/document-code-editing'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentFieldLocked, documentTextFieldParagraphs, documentTextFields } from '../model/document-text-fields'
import { rebaseDocumentTableViewSelection } from '../model/document-table-selection'
import { reconcileDocumentNotesAfterStructure } from '../notes/document-notes'
import { codeBlockData, indentCodeBlockWithSelection } from '../code-blocks/code-blocks'
import { validateDocumentRunPatch } from '../model/document-run-range'
import { clearDocumentQuoteParagraphBorders, type DocumentQuoteStyle } from '../model/document-structured-appearance'
import { planDocumentTableFieldAnchors } from '../services/document-table-anchors'
import { setDocumentTextFields, documentTextFieldRanges } from '../model/document-text-fields'
import { reconcileDocumentTocFieldParents } from '../toc/document-toc-edit'
import { insertDocumentBlocksAtPoint } from '../services/document-block-insertion'
import { setDocumentCodeFontFamily } from '../code-blocks/document-code-fonts'
import { documentUsesModernFlavor, clearDocumentQuotePagination, DOCUMENT_PARAGRAPH_PAGINATION_FIELDS, initializeDocumentQuotePagination, reconcileDocumentQuotePagination } from '../model/document-paragraph-pagination'

export interface DocumentColumnGroupCreateOptions {
  columnGroupId?: string
  columnIds?: string[]
  columnCount?: number
  gap?: number
  horizontalPadding?: number
  minHeight?: number
  widthRatios?: number[]
  minWidths?: Array<number | null>
  layout?: DocumentColumnGroup['layout']
  responsive?: DocumentColumnGroup['responsive']
}

export type DocumentStructureCommand =
  | DocumentMoveBlockCommand
  | { id: 'doc.command.toggle-structured-block'; blockType: Extract<DocumentDecoratedBlockType, 'quote' | 'callout' | 'code'>; callout?: Partial<DocumentCalloutConfig>; code?: Partial<DocumentCodeConfig>; fontFamily?: string; quote?: Partial<DocumentQuoteStyle>; textColor?: string | null }
  | { id: 'doc.command.wrap-structured-block'; blockType: DocumentDecoratedBlockType; blockId?: string; blockIds?: string[]; callout?: Partial<DocumentCalloutConfig>; code?: Partial<DocumentCodeConfig>; fontFamily?: string; quote?: Partial<DocumentQuoteStyle>; textColor?: string | null }
  | { id: 'doc.command.insert-structured-block'; blockType: DocumentDecoratedBlockType; blockId?: string; afterBlockId?: string; at?: DocumentPoint; source?: string; callout?: Partial<DocumentCalloutConfig>; code?: Partial<DocumentCodeConfig>; fontFamily?: string; quote?: Partial<DocumentQuoteStyle>; textColor?: string | null }
  | { id: 'doc.command.unwrap-structured-block'; blockId: string }
  | { id: 'doc.command.convert-structured-block'; blockId: string; blockType: DocumentDecoratedBlockType }
  | { id: 'doc.command.remove-structured-block'; blockId: string }
  | { id: 'doc.command.exit-structured-block'; blockId: string }
  | { id: 'docs-callout.command.reset-colors'; blockId: string }
  | { id: 'docs-callout.command.set-text-color'; blockId: string; value: string | null }
  | { id: 'docs-callout.command.update'; blockId: string; config: Partial<DocumentCalloutConfig> }
  | { id: 'docs-callout.command.unwrap'; blockId: string }
  | { id: 'docs-callout.command.delete'; blockId?: string }
  | { id: 'docs-quote.command.unwrap'; blockId: string }
  | { id: 'docs-quote.command.remove'; blockId: string }
  | { id: 'docs-quote.command.update-style'; blockId: string; lineColor?: string; textColor?: string }
  | { id: 'docs-quote.command.insert-below'; afterBlockId?: string }
  | { id: 'docs-callout.command.insert-below'; afterBlockId?: string }
  | { id: 'docs-quote.command.insert'; blockIds?: string[] }
  | { id: 'docs-callout.command.insert'; blockIds?: string[] }
  | { id: 'docs-quote.command.exit'; blockId: string }
  | { id: 'docs-quote.command.cancel-empty-paragraph'; blockId: string }
  | { id: 'docs-callout.command.cancel-empty-paragraph'; blockId: string }
  | { id: 'docs-callout.command.consume-boundary-delete'; blockId: string }
  | { id: 'doc.command.update-callout'; blockId: string; patch: Partial<DocumentCalloutConfig>; textColor?: string | null }
  | { id: 'doc.command.update-quote-style'; blockId: string; patch: Partial<DocumentQuoteStyle> }
  | { id: 'doc.command.update-code-settings'; blockId: string; patch: Partial<DocumentCodeConfig> }
  | { id: 'doc.command.set-code-font-family'; blockId: string; fontFamily: string }
  | { id: 'doc.command.update-code-block'; blockId: string; source?: string; patch?: Partial<DocumentCodeConfig>; fontFamily?: string; host?: DocumentAuxiliaryBlockHost }
  | { id: 'doc.command.indent-code-block'; blockId: string; direction: -1 | 1 }
  | { id: 'doc.command.normalize-column-groups' }
  | { id: 'doc.command.menu-insert-column-group'; columnCount: number; afterBlockId?: string }
  | ({ id: 'doc.command.insert-column-group'; afterBlockId?: string; at?: DocumentPoint } & DocumentColumnGroupCreateOptions)
  | ({ id: 'doc.command.wrap-column-group'; blockIds?: string[] } & DocumentColumnGroupCreateOptions)
  | { id: 'doc.command.resize-column-group'; columnGroupId: string; widthRatios: number[] }
  | { id: 'doc.command.delete-column-group'; columnGroupId: string }
  | { id: 'doc.command.delete-column'; columnGroupId: string; columnId: string }
  | { id: 'doc.command.add-column'; columnGroupId: string; targetColumnId: string; columnId?: string; position: 'left' | 'right' }
  | { id: 'doc.command.update-column-group'; blockId: string; patch?: Partial<Pick<DocumentColumnGroup, 'gap' | 'horizontalPadding' | 'minHeight' | 'layout' | 'responsive'>>; widthRatios?: number[]; minWidths?: Array<number | null> }
  | { id: 'doc.command.add-column'; blockId: string; columnId?: string; newColumnId?: string; position?: 'before' | 'after' }
  | { id: 'doc.command.remove-column'; blockId: string; columnId: string; keepContents?: boolean }
  | { id: 'doc.command.move-column'; blockId: string; columnId: string; index: number }
  | { id: 'doc.command.set-column-text'; blockId: string; columnId: string; text: string }
  | { id: 'doc.command.insert-column-paragraph'; blockId: string; columnId: string; index: number; text?: string; paragraphId?: string }

const ids = new Set<DocumentStructureCommand['id']>(['doc.command.toggle-structured-block', 'doc.command.wrap-structured-block', 'doc.command.insert-structured-block',
  'docs-callout.command.reset-colors',
  'docs-callout.command.set-text-color',
  'docs-callout.command.update',
  'docs-callout.command.unwrap',
  'docs-callout.command.delete',
  'docs-quote.command.unwrap',
  'docs-quote.command.remove',
  'docs-quote.command.update-style',
  'docs-quote.command.insert-below',
  'docs-callout.command.insert-below',
  'docs-quote.command.insert',
  'docs-callout.command.insert',
  'docs-quote.command.exit', 'docs-quote.command.cancel-empty-paragraph', 'docs-callout.command.cancel-empty-paragraph', 'docs-callout.command.consume-boundary-delete',
  'doc.command.unwrap-structured-block', 'doc.command.convert-structured-block', 'doc.command.remove-structured-block', 'doc.command.exit-structured-block', 'doc.command.update-callout', 'doc.command.update-quote-style', 'doc.command.update-code-settings', 'doc.command.set-code-font-family', 'doc.command.update-code-block', 'doc.command.indent-code-block',
  'doc.command.move-block', 'doc.command.menu-insert-column-group', 'doc.command.normalize-column-groups', 'doc.command.insert-column-group', 'doc.command.wrap-column-group', 'doc.command.update-column-group', 'doc.command.add-column',
  'doc.command.resize-column-group', 'doc.command.delete-column-group', 'doc.command.delete-column',
  'doc.command.remove-column', 'doc.command.move-column', 'doc.command.set-column-text', 'doc.command.insert-column-paragraph'])
export function isDocumentStructureCommand(command: { id: string }): command is DocumentStructureCommand {
  return ids.has(command.id as DocumentStructureCommand['id'])
}

export function documentStructuredBlockAtSelection(model: DocumentModel, selection: DocumentSelection, type?: DocumentBlock['type']): DocumentBlock | undefined {
  const id = selection.tableSelection?.tableId ?? selection.focus.cellBlockId ?? selection.focus.blockId
  return documentBlockAncestry(model, id)?.reverse().find(block => isDocumentStructuredBlock(block) && (type === undefined || block.type === type))
}

interface BlockRange { container: DocumentBlock[]; blocks: DocumentBlock[]; start: number; end: number }
function blocksForSelection(model: DocumentModel, selection: DocumentSelection, blockIds?: readonly string[]): BlockRange {
  if (blockIds && (!blockIds.length || new Set(blockIds).size !== blockIds.length)) throw new RangeError('高级块范围必须包含唯一的块身份。')
  let firstId: string, lastId: string
  if (blockIds) { firstId = blockIds[0]!; lastId = blockIds.at(-1)! }
  else if (selection.tableSelection) {
    if (selection.tableSelection.kind !== 'table') throw new RangeError('请选择完整表格后再包裹高级块。')
    firstId = lastId = selection.tableSelection.tableId
  } else {
    const { start, end } = orderedSelection(model, selection)
    firstId = start.cellBlockId ?? start.blockId; lastId = end.cellBlockId ?? end.blockId
    if (firstId !== lastId && end.offset === 0) {
      const targets = textTargets(model), position = targets.findIndex(target => (target.cellBlockId ?? target.blockId) === lastId)
      if (position > 0) lastId = targets[position - 1]!.cellBlockId ?? targets[position - 1]!.blockId
    }
  }
  const container = findDocumentBlockContainer(model, firstId), start = container?.findIndex(block => block.id === firstId) ?? -1
  const end = container?.findIndex(block => block.id === lastId) ?? -1
  if (!container || start < 0 || end < start || findDocumentBlockContainer(model, lastId) !== container) throw new RangeError('高级块不能切开不同内容容器。')
  const blocks = container.slice(start, end + 1)
  if (blockIds && (blocks.length !== blockIds.length || blocks.some((block, index) => block.id !== blockIds[index]))) throw new RangeError('高级块范围必须在一个内容容器中连续排列。')
  if (blocks.some(block => block.type === DocBlockType.SectionBreak)) throw new RangeError('高级块不能包含独立分节。')
  return { container, blocks, start, end }
}

/** Read-only counterpart of the wrap command's block-range validation. */
export function documentWrapSelectionState(model: DocumentModel, selection: DocumentSelection): { available: boolean; reason?: string } {
  try {
    const range = blocksForSelection(model, selection)
    controlsForWrap(model, range)
    if (!selection.tableSelection) assertDocumentTextSelectionEditable(model, selection)
    return { available: true }
  } catch (error) {
    if (error instanceof Error) return { available: false, reason: error.message }
    throw error
  }
}

function freshParagraph(model: DocumentModel, text = '', code = false): DocumentBlock {
  const defaults = documentDefaultStyle(model), paragraph = createParagraph(text, { ...defaults.text, ...(code ? { fontFamily: 'Consolas' } : {}) })
  paragraph.style = { ...defaults.paragraph, ...(code ? { lineHeight: 1.35, spaceBefore: 0, spaceAfter: 0 } : {}) }
  for (const key of DOCUMENT_PARAGRAPH_PAGINATION_FIELDS) delete paragraph.style[key]
  return paragraph
}
function structureId(model: DocumentModel, prefix: string, requested?: string): string {
  if (requested === undefined) return documentId(prefix)
  if (typeof requested !== 'string' || !requested.trim() || requested.length > 4096 || findDocumentBlock(model, requested)) throw new RangeError('高级块身份无效或已经存在。')
  let columnExists = false
  visitDocumentBlocks(model.blocks, block => { if (block.columns?.columns.some(column => column.id === requested)) columnExists = true })
  if (columnExists) throw new RangeError('栏身份已经存在。')
  return requested
}
function createContainer(model: DocumentModel, type: DocumentDecoratedBlockType, children: DocumentBlock[], callout?: Partial<DocumentCalloutConfig>, code?: Partial<DocumentCodeConfig>, blockId?: string): DocumentBlock {
  const block = freshParagraph(model); block.id = structureId(model, type, blockId); block.type = type; block.runs = []; block.children = children
  block.style = { ...block.style, spaceBefore: 8, spaceAfter: 8 }
  if (type === DocBlockType.Callout) { block.callout = { ...defaultDocumentCalloutConfig(), ...callout }; validateDocumentCalloutConfig(block.callout) }
  if (type === DocBlockType.Code) { block.code = { ...defaultDocumentCodeConfig(), ...code }; validateDocumentCodeConfig(block.code) }
  if (type === DocBlockType.Quote) initializeDocumentQuotePagination(block)
  return block
}

function createColumns(model: DocumentModel, command: DocumentColumnGroupCreateOptions, firstBlocks?: DocumentBlock[]): DocumentBlock {
  const count = command.columnCount ?? command.widthRatios?.length ?? 2
  if (!Number.isSafeInteger(count) || count < DOCUMENT_COLUMN_GROUP_MIN_COLUMNS || count > DOCUMENT_COLUMN_GROUP_MAX_COLUMNS
    || command.widthRatios && command.widthRatios.length !== count || command.minWidths && command.minWidths.length !== count
    || command.columnIds && (command.columnIds.length !== count || new Set(command.columnIds).size !== count)) throw new RangeError('多栏组必须包含 2 至 5 栏及对应的比例。')
  const block = freshParagraph(model); block.id = structureId(model, 'columns', command.columnGroupId); block.type = 'columns'; block.runs = []
  block.columns = { version: 1, gap: command.gap ?? 12, layout: command.layout ?? 'fixed', responsive: command.responsive ?? 'stack', columns: Array.from({ length: count }, (_, index) => ({
    id: structureId(model, 'column', command.columnIds?.[index]), widthRatio: command.widthRatios?.[index] ?? 1,
    ...(command.minWidths?.[index] == null ? {} : { minWidth: command.minWidths[index]! }), blocks: index === 0 && firstBlocks ? firstBlocks : [freshParagraph(model)] })) }
  if (command.horizontalPadding !== undefined) block.columns.horizontalPadding = command.horizontalPadding
  if (command.minHeight !== undefined) block.columns.minHeight = command.minHeight
  validateDocumentColumnGroup(block.columns)
  if (block.columns.columns.some(column => column.id === block.id)) throw new RangeError('多栏组与栏不能共享身份。')
  return block
}

function setStructuredTextColor(model: DocumentModel, wrapper: DocumentBlock, value: string | null | undefined): void {
  if (value === undefined) return
  const patch = value === null ? documentRunFormatPatch({}, ['color']) : { color: value }
  validateDocumentRunPatch(patch)
  const owned = new Set(documentTextFieldParagraphs({ blocks: wrapper.children ?? wrapper.columns?.columns.flatMap(column => column.blocks) ?? [wrapper] }).map(paragraph => paragraph.block.id))
  for (const target of textTargets(model)) {
    const id = target.cellBlockId ?? target.blockId
    if (!owned.has(id)) continue
    const block = findDocumentBlock(model, id)!
    assertDocumentTextSelectionEditable(model, { anchor: { ...target, offset: 0 }, focus: { ...target, offset: runText(block.runs).length } })
    block.runs = block.runs.map(run => applyRunPatch(run, patch))
  }
}
function setQuoteStyle(model: DocumentModel, block: DocumentBlock, patch: Partial<DocumentQuoteStyle>): void {
  if (block.type !== DocBlockType.Quote) throw new TypeError('当前块不是引用块。')
  if (patch.lineColor !== undefined) {
    validateDocumentRunPatch({ color: patch.lineColor })
    block.metadata.quoteStyle = { version: 1, lineColor: patch.lineColor }
  }
  setStructuredTextColor(model, block, patch.textColor)
}

/** Validate every intersecting block control before a toolbar preview or a mutation. */
function controlsForWrap(model: DocumentModel, range: BlockRange) {
  return (model.contentControls ?? []).flatMap(control => {
    if (!control.blockRange) return []
    const owned = resolveDocumentContentControlBlocks(model, control.blockRange)
    if (owned.container !== range.container || owned.endIndex < range.start || owned.startIndex > range.end) return []
    if (owned.startIndex <= range.start && owned.endIndex >= range.end) return [{ control, owned }]
    if (owned.startIndex < range.start || owned.endIndex > range.end) throw new RangeError('高级块不能切开内容控件的完整块范围。')
    return []
  })
}

function remapControlsForWrap(model: DocumentModel, range: BlockRange, wrapper: DocumentBlock): void {
  for (const { control, owned } of controlsForWrap(model, range)) {
    const ids = [...owned.blockIds]
    ids.splice(range.start - owned.startIndex, range.blocks.length, wrapper.id)
    control.blockRange = { blockIds: ids }
  }
}
function remapControlsForUnwrap(model: DocumentModel, wrapper: DocumentBlock, children: DocumentBlock[]): void {
  for (const control of model.contentControls ?? []) if (control.blockRange?.blockIds.includes(wrapper.id)) {
    const ids = [...control.blockRange.blockIds], at = ids.indexOf(wrapper.id)
    ids.splice(at, 1, ...children.map(block => block.id)); control.blockRange = { blockIds: ids }
  }
}
/** Preserve paragraph identity and control ownership while peeling inner wrappers first. */
function normalizeColumnTree(model: DocumentModel, blocks: DocumentBlock[], inside: boolean, affected: Set<string>, identities: Set<string>): void {
  for (let index = 0; index < blocks.length; index++) {
    const block = blocks[index]!
    const isGroup = block.type === DocBlockType.Columns
    for (const children of documentBlockChildContainers(block)) normalizeColumnTree(model, children, inside || isGroup, affected, identities)
    if (!isGroup) continue
    const group = block.columns
    if (!group || !Array.isArray(group.columns) || block.runs.length || block.children !== undefined)
      throw new RangeError('多栏组缺少可安全展开的栏内容。')
    if (inside || !documentColumnCountValid(group.columns.length)) {
      const children = group.columns.flatMap(column => column.blocks)
      if (!children.length) children.push(freshParagraph(model))
      remapControlsForUnwrap(model, block, children)
      affected.add(block.id)
      for (const child of children) affected.add(child.id)
      blocks.splice(index, 1, ...children)
      index += children.length - 1
      continue
    }
    if (group.layout == null) { group.layout = 'fixed'; affected.add(block.id) }
    if (group.responsive == null) { group.responsive = 'stack'; affected.add(block.id) }
    const gap = normalizedDocumentColumnGap(group.gap)
    if (gap !== group.gap) { group.gap = gap; affected.add(block.id) }
    for (const [position, column] of group.columns.entries()) {
      if (column.id == null) {
        column.id = missingDocumentColumnId(identities, block.id, position)
        affected.add(block.id)
      }
      const ratio = normalizedDocumentColumnRatio(column.widthRatio)
      if (ratio !== column.widthRatio) { column.widthRatio = ratio; affected.add(block.id) }
    }
    validateDocumentColumnGroup(group)
  }
}
function insertionContainer(model: DocumentModel, selection: DocumentSelection, afterBlockId?: string): { container: DocumentBlock[]; index: number } {
  const id = afterBlockId ?? selection.tableSelection?.tableId ?? selection.focus.cellBlockId ?? selection.focus.blockId
  const container = findDocumentBlockContainer(model, id), index = container?.findIndex(block => block.id === id) ?? -1
  if (!container || index < 0) throw new RangeError('高级块插入位置已不存在。')
  return { container, index: index + 1 }
}
function selectionInBlock(model: DocumentModel, block: DocumentBlock): DocumentSelection {
  const owned = new Set<string>(), visit = (blocks: DocumentBlock[]) => { for (const block of blocks) { owned.add(block.id); for (const child of documentBlockChildContainers(block)) visit(child) } }
  visit([block])
  const target = textTargets(model).find(target => owned.has(target.cellBlockId ?? target.blockId))
  if (!target) throw new RangeError('高级块缺少可编辑的输入段落。')
  return collapsedSelection({ ...target, offset: 0 })
}

/** Complete wrappers are reconciled against the original model after the whole deletion. */
function removeBlockResources(model: DocumentModel, blocks: readonly DocumentBlock[]): Set<string> {
  const removed = new Set<string>()
  const visit = (content: readonly DocumentBlock[]) => {
    for (const block of content) {
      removed.add(block.id)
      if (documentTextFields(block).some(documentFieldLocked)) throw new RangeError('删除高级块不能移除锁定的字段。')
      for (const child of documentBlockChildContainers(block)) visit(child)
    }
  }
  visit(blocks)
  for (const control of model.contentControls ?? []) {
    if (control.blockRange || !removed.has(control.tableRowRange?.tableId ?? control.blockId)) continue
    if (control.lock && control.lock !== 'unlocked') throw new RangeError('删除高级块不能移除锁定的内容控件。')
  }
  model.contentControls = model.contentControls?.filter(control => !!control.blockRange || !removed.has(control.tableRowRange?.tableId ?? control.blockId))
  for (const [id, comment] of Object.entries(model.comments ?? {})) {
    comment.anchor = comment.anchor.filter(anchor => !removed.has(anchor.blockId))
    if (!comment.anchor.length) delete model.comments![id]
    else comment.referenceText = comment.anchor.map(anchor => anchor.text).join('\n')
  }
  return removed
}

function selectionAfterRemoval(model: DocumentModel, beforeTargets: ReturnType<typeof textTargets>, removed: ReadonlySet<string>,
  selection: DocumentSelection, replacement?: DocumentBlock): DocumentSelection {
  if (!removed.has(selection.anchor.cellBlockId ?? selection.anchor.blockId)
    && !removed.has(selection.focus.cellBlockId ?? selection.focus.blockId)
    && !removed.has(selection.tableSelection?.tableId ?? '')) return selection
  if (replacement) return selectionInBlock(model, replacement)
  const first = beforeTargets.findIndex(target => removed.has(target.cellBlockId ?? target.blockId))
  const following = beforeTargets.slice(Math.max(0, first)).find(target => !removed.has(target.cellBlockId ?? target.blockId))
  if (following) return collapsedSelection(clampPoint(model, { ...following, offset: 0 }))
  const preceding = beforeTargets.slice(0, Math.max(0, first)).at(-1)
  if (preceding) return collapsedSelection(clampPoint(model, { ...preceding, offset: Number.MAX_SAFE_INTEGER }))
  const target = textTargets(model)[0]
  if (!target) throw new RangeError('删除高级块后缺少输入段落。')
  return collapsedSelection({ ...target, offset: 0 })
}

/** Map stream-token boundaries to immediate siblings. Never climb out of a
 * nested table, column or code block by matching a distant ancestor. */
export function documentDecoratedBoundaryCommand(model: DocumentModel, selection: DocumentSelection,
  key: 'enter' | 'backward' | 'forward'): DocumentStructureCommand | undefined {
  if (selection.tableSelection || !selectionCollapsed(selection)) return
  const point = selection.focus, id = point.cellBlockId ?? point.blockId
  const siblings = findDocumentBlockContainer(model, id)
  if (!siblings) return
  const index = siblings.findIndex(item => item.id === id), paragraph = siblings[index]
  if (!paragraph || !isDocumentTextBlock(paragraph)) return
  const text = runText(paragraph.runs)
  const owner = documentStructuredBlockAtSelection(model, selection)
  if (key === 'enter') {
    if (owner?.type === DocBlockType.Quote && owner.children?.at(-1) === paragraph && !text && point.offset === 0)
      return { id: 'docs-quote.command.exit', blockId: owner.id }
    return
  }
  const preceding = siblings[index - 1], following = siblings[index + 1]
  if (point.offset === 0 && !text && paragraph.type === DocBlockType.Paragraph && preceding?.children?.length
    && (preceding.type === DocBlockType.Quote || preceding.type === DocBlockType.Callout)) {
    return { id: preceding.type === DocBlockType.Quote ? 'docs-quote.command.cancel-empty-paragraph' : 'docs-callout.command.cancel-empty-paragraph', blockId: preceding.id }
  }
  if (owner?.children?.[0] === paragraph && point.offset === 0) {
    if (owner.type === DocBlockType.Quote) return { id: 'docs-quote.command.cancel-empty-paragraph', blockId: owner.id }
    if (owner.type === DocBlockType.Callout && key === 'backward') return { id: 'docs-callout.command.consume-boundary-delete', blockId: owner.id }
  }
  if (key === 'forward' && point.offset === text.length && following?.type === DocBlockType.Callout) {
    return { id: 'docs-callout.command.consume-boundary-delete', blockId: following.id }
  }
}

/** One candidate covers content, controls, fields, permissions and the resulting input point. */
export function executeDocumentStructureCommand(model: DocumentModel, selection: DocumentSelection, command: DocumentStructureCommand,
  context: DocumentPermissionContext): DocumentSelection {
  if (command.id === 'doc.command.menu-insert-column-group') {
    if (!documentUsesModernFlavor(model)) throw new RangeError('分栏菜单仅适用于现代文档。')
    if (!Number.isInteger(command.columnCount) || !documentColumnCountValid(command.columnCount)) throw new RangeError('请选择 2 至 5 栏。')
    if (command.afterBlockId === undefined && (selection.tableSelection || !selectionCollapsed(selection))) throw new RangeError('请选择一个分栏插入位置。')
    const afterBlockId = command.afterBlockId ?? selection.focus.cellBlockId ?? selection.focus.blockId
    const anchor = model.blocks.find(block => block.id === afterBlockId)
    if (!anchor || anchor.type === DocBlockType.Columns || command.afterBlockId === undefined && !isDocumentTextBlock(anchor))
      throw new RangeError('分栏菜单需要顶层段落、块或表格边界。')
    return executeDocumentStructureCommand(model, selection, { id: 'doc.command.insert-column-group', afterBlockId, columnCount: command.columnCount }, context)
  }
  if (command.id === 'docs-quote.command.insert-below' || command.id === 'docs-callout.command.insert-below') {
    const blockType = command.id === 'docs-quote.command.insert-below' ? 'quote' : 'callout'
    const active = documentStructuredBlockAtSelection(model, selection)
    const afterBlockId = command.afterBlockId ?? (active?.type === DocBlockType.Columns ? undefined : active?.id)
    return executeDocumentStructureCommand(model, selection, { id: 'doc.command.insert-structured-block', blockType,
      ...(afterBlockId === undefined ? {} : { afterBlockId }) }, context)
  }
  if (command.id === 'docs-quote.command.insert' || command.id === 'docs-callout.command.insert') {
    const blockType = command.id === 'docs-quote.command.insert' ? 'quote' : 'callout'
    const range = blocksForSelection(model, selection, command.blockIds)
    const active = documentBlockAncestry(model, range.blocks[0]!.id)?.reverse().find(isDocumentStructuredBlock)
    if (active && active.type !== DocBlockType.Columns) {
      if (active.type !== blockType || !range.blocks.every(item => active.children?.includes(item))) throw new RangeError('选区与当前高级块不匹配。')
      return executeDocumentStructureCommand(model, selection, { id: 'doc.command.unwrap-structured-block', blockId: active.id }, context)
    }
    return executeDocumentStructureCommand(model, selection, { id: 'doc.command.wrap-structured-block', blockType,
      blockIds: range.blocks.map(item => item.id) }, context)
  }
  if (command.id === 'docs-callout.command.delete' || command.id === 'docs-callout.command.unwrap'
    || command.id === 'docs-quote.command.remove' || command.id === 'docs-quote.command.unwrap') {
    const type = command.id === 'docs-callout.command.delete' || command.id === 'docs-callout.command.unwrap' ? 'callout' : 'quote'
    const blockId = command.blockId ?? (command.id === 'docs-callout.command.delete' ? documentStructuredBlockAtSelection(model, selection)?.id : undefined)
    if (!blockId || findDocumentBlock(model, blockId)?.type !== type) throw new RangeError('引用或标注的目标已改变。')
    const remove = command.id === 'docs-callout.command.delete' || command.id === 'docs-quote.command.remove'
    return executeDocumentStructureCommand(model, selection, { id: remove ? 'doc.command.remove-structured-block' : 'doc.command.unwrap-structured-block', blockId }, context)
  }
  if (command.id === 'docs-quote.command.update-style') {
    if (command.lineColor == null && command.textColor == null) throw new TypeError('请提供引用线颜色或文字颜色。')
    const patch: Partial<DocumentQuoteStyle> = {}
    if (command.lineColor != null) patch.lineColor = command.lineColor
    if (command.textColor != null) patch.textColor = command.textColor
    return executeDocumentStructureCommand(model, selection, { id: 'doc.command.update-quote-style', blockId: command.blockId, patch }, context)
  }
  if (command.id === 'docs-callout.command.update' || command.id === 'docs-callout.command.set-text-color' || command.id === 'docs-callout.command.reset-colors') {
    if (command.id === 'docs-callout.command.update' && (!command.config || typeof command.config !== 'object' || Array.isArray(command.config))) throw new TypeError('标注配置无效。')
    if (command.id === 'docs-callout.command.set-text-color' && command.value !== null && typeof command.value !== 'string') throw new TypeError('标注文字颜色无效。')
    const patch = command.id === 'docs-callout.command.update' ? command.config : command.id === 'docs-callout.command.reset-colors' ? defaultDocumentCalloutColors() : {}
    return executeDocumentStructureCommand(model, selection, { id: 'doc.command.update-callout', blockId: command.blockId, patch,
      ...(command.id === 'docs-callout.command.update' ? {} : { textColor: command.id === 'docs-callout.command.reset-colors' ? null : command.value }) }, context)
  }
  if (command.id === 'doc.command.toggle-structured-block') {
    const active = documentStructuredBlockAtSelection(model, selection, command.blockType)
    if (active) return executeDocumentStructureCommand(model, selection, { id: 'doc.command.unwrap-structured-block', blockId: active.id }, context)
    return executeDocumentStructureCommand(model, selection, { id: 'doc.command.wrap-structured-block', blockType: command.blockType,
      ...(command.callout ? { callout: command.callout } : {}), ...(command.code ? { code: command.code } : {}),
      ...(command.fontFamily ? { fontFamily: command.fontFamily } : {}), ...(command.quote ? { quote: command.quote } : {}),
      ...(command.textColor === undefined ? {} : { textColor: command.textColor }) }, context)
  }
  if (command.id === 'doc.command.update-code-block') return updateDocumentStructuredCodeBlock(model, selection, command, context).selection
  if (command.id === 'doc.command.indent-code-block') return indentCodeBlockWithSelection(model, command.blockId, selection, command.direction, context)
  const candidate = cloneModel(model), currentSelection = cloneModel(selection)
  const removedIds = new Set<string>()
  const affectedIds = new Set<string>()
  let nextSelection = currentSelection
  if (command.id === 'doc.command.move-block') {
    const entries = documentBlockMoveEntries(candidate, command.blockId)
    const source = entries.get(command.blockId), target = entries.get(command.targetBlockId)
    if (!source || !target || !['before', 'after'].includes(command.position)) throw new RangeError('移动目标不存在或跨越了单元格、容器边界。')
    if (source.hasColumns && target.columnGroupId) throw new RangeError('不能将分栏结构移入另一栏。')
    if (!documentBlockMoveAllowed(source, target, command.position)) return currentSelection
    const moved = documentMovedBlockSelection(candidate, source.block)
    if (source.block.type !== DocBlockType.Table) assertDocumentTextSelectionEditable(candidate, moved)
    for (const entry of [source, target]) {
      affectedIds.add(entry.block.id)
      if (entry.columnGroupId) affectedIds.add(entry.columnGroupId)
    }
    source.container.splice(source.index, 1)
    const at = target.container.indexOf(target.block) + (command.position === 'after' ? 1 : 0)
    target.container.splice(at, 0, source.block)
    if (source.columnGroupId && !textTargets({ blocks: source.container }).length) {
      const empty = freshParagraph(candidate)
      source.container.push(empty)
      affectedIds.add(empty.id)
    }
    nextSelection = documentMovedBlockSelection(candidate, source.block)
  } else if (command.id === 'doc.command.normalize-column-groups') {
    const identities = new Set<string>()
    visitDocumentBlocks(candidate.blocks, block => identities.add(block.id))
    visitDocumentBlocks(candidate.blocks, block => {
      for (const column of block.columns?.columns ?? []) if (column.id != null) reserveDocumentColumnId(identities, column.id)
    })
    normalizeColumnTree(candidate, candidate.blocks, false, affectedIds, identities)
    if (!affectedIds.size) return currentSelection
  } else if (command.id === 'doc.command.wrap-structured-block' || command.id === 'doc.command.wrap-column-group') {
    const range = blocksForSelection(candidate, currentSelection, command.blockIds)
    if (!currentSelection.tableSelection) assertDocumentTextSelectionEditable(model, currentSelection)
    if (command.id === 'doc.command.wrap-structured-block' && command.blockType === DocBlockType.Code && range.blocks.some(block => !isDocumentTextBlock(block))) throw new RangeError('代码块需要完整的文本段落。')
    const wrapper = command.id === 'doc.command.wrap-column-group' ? createColumns(candidate, command, range.blocks)
      : createContainer(candidate, command.blockType, range.blocks, command.callout, command.code, command.blockId)
    remapControlsForWrap(candidate, range, wrapper)
    range.container.splice(range.start, range.blocks.length, wrapper)
    for (const block of range.blocks) affectedIds.add(block.id)
    affectedIds.add(wrapper.id)
    if (command.id === 'doc.command.wrap-structured-block') {
      if (command.quote) setQuoteStyle(candidate, wrapper, command.quote)
      setStructuredTextColor(candidate, wrapper, command.textColor)
      if (command.fontFamily !== undefined) {
        if (command.blockType !== DocBlockType.Code) throw new TypeError('等宽字体命令需要代码块。')
        for (const id of setDocumentCodeFontFamily(candidate, wrapper, command.fontFamily)) affectedIds.add(id)
      }
    }
  } else if (command.id === 'doc.command.insert-structured-block' || command.id === 'doc.command.insert-column-group') {
    const block = command.id === 'doc.command.insert-column-group' ? createColumns(candidate, command)
      : createContainer(candidate, command.blockType, (command.source ?? '').replace(/\r\n?/g, '\n').split('\n').map(text => freshParagraph(candidate, text, command.blockType === DocBlockType.Code)), command.callout, command.code, command.blockId)
    if (command.at) {
      assertDocumentTextSelectionEditable(candidate, collapsedSelection(command.at))
      insertDocumentBlocksAtPoint(candidate, command.at, [block]); affectedIds.add(command.at.cellBlockId ?? command.at.blockId)
    } else {
      const at = insertionContainer(candidate, currentSelection, command.afterBlockId)
      affectedIds.add(at.container[at.index - 1]!.id)
      const next = at.container[at.index]
      if (command.id === 'doc.command.insert-column-group' && documentUsesModernFlavor(candidate) && at.container === candidate.blocks
        && (!next || next.type === DocBlockType.SectionBreak)) {
        const trailing = freshParagraph(candidate)
        at.container.splice(at.index, 0, block, trailing)
        affectedIds.add(trailing.id)
      } else at.container.splice(at.index, 0, block)
    }
    nextSelection = selectionInBlock(candidate, block); affectedIds.add(block.id)
    if (command.id === 'doc.command.insert-structured-block') {
      if (command.quote) setQuoteStyle(candidate, block, command.quote)
      setStructuredTextColor(candidate, block, command.textColor)
      if (command.fontFamily !== undefined) {
        if (command.blockType !== DocBlockType.Code) throw new TypeError('等宽字体命令需要代码块。')
        for (const id of setDocumentCodeFontFamily(candidate, block, command.fontFamily)) affectedIds.add(id)
      }
    }
  } else {
    const addressedGroup = 'columnGroupId' in command
    const block = findDocumentBlock(candidate, 'columnGroupId' in command ? command.columnGroupId : command.blockId)
    if (addressedGroup && (block?.type !== DocBlockType.Columns || !block.columns)) throw new RangeError('目标多栏组已不存在。')
    const legacy = block && !isDocumentStructuredBlock(block) && (block.type === DocBlockType.Quote || !!codeBlockData(block))
    if (!block || !isDocumentStructuredBlock(block) && !legacy) throw new RangeError('高级块已不存在。')
    affectedIds.add(block.id)
    if (command.id === 'docs-quote.command.exit' || command.id === 'docs-quote.command.cancel-empty-paragraph'
      || command.id === 'docs-callout.command.cancel-empty-paragraph' || command.id === 'docs-callout.command.consume-boundary-delete') {
      const valid = (command.id === 'docs-quote.command.exit' ? ['enter'] as const : ['backward', 'forward'] as const).some(key => {
        const action = documentDecoratedBoundaryCommand(candidate, currentSelection, key)
        return action?.id === command.id && 'blockId' in action && action.blockId === block.id
      })
      if (!valid || !block.children?.length) throw new RangeError('引用或标注的段落边界已改变。')
      if (command.id === 'docs-callout.command.consume-boundary-delete') return currentSelection
      const container = findDocumentBlockContainer(candidate, block.id)!, at = container.indexOf(block)
      const targetId = currentSelection.focus.cellBlockId ?? currentSelection.focus.blockId
      assertDocumentTextSelectionEditable(candidate, currentSelection)
      const trailing = container[at + 1]
      if (trailing?.id === targetId) {
        const last = documentTextFieldParagraphs({ blocks: block.children }).at(-1)?.block
        if (!last) throw new RangeError('高级块末尾缺少文字段落。')
        for (const id of removeBlockResources(candidate, [trailing])) removedIds.add(id)
        container.splice(at + 1, 1)
        const point = selectionInBlock(candidate, last).focus
        nextSelection = collapsedSelection({ ...point, offset: runText(last.runs).length })
      } else {
        const exit = command.id === 'docs-quote.command.exit'
        const paragraph = block.children[exit ? block.children.length - 1 : 0]!
        const detached = { ...block, metadata: { ...block.metadata }, children: [paragraph] }
        clearDocumentQuoteParagraphBorders(detached)
        clearDocumentQuotePagination(detached)
        const replacement = block.children.length === 1 ? [paragraph] : exit ? [block, paragraph] : [paragraph, block]
        remapControlsForUnwrap(candidate, block, replacement)
        block.children.splice(exit ? block.children.length - 1 : 0, 1)
        container.splice(at, 1, ...replacement)
        affectedIds.add(paragraph.id)
        nextSelection = selectionInBlock(candidate, paragraph)
      }
    } else if (command.id === 'doc.command.convert-structured-block') {
      if (!block.children || !['quote', 'callout', 'code'].includes(block.type)) throw new TypeError('转换需要完整的引用、标注或代码容器。')
      if (command.blockType === DocBlockType.Code && block.children.some(child => !isDocumentTextBlock(child))) throw new RangeError('代码块需要完整的文本段落。')
      if (block.type !== command.blockType) {
        const prior = block.metadata.documentStructuredTypeSources
        const sources: Record<string, unknown> = prior && typeof prior === 'object' && !Array.isArray(prior) ? { ...prior } : {}
        if (block.code) sources.code = cloneModel(block.code)
        if (block.callout) sources.callout = cloneModel(block.callout)
        if (block.type === DocBlockType.Quote) { clearDocumentQuoteParagraphBorders(block); clearDocumentQuotePagination(block) }
        block.type = command.blockType; delete block.code; delete block.callout
        const record = (value: unknown) => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
        if (block.type === DocBlockType.Code) { block.code = { ...defaultDocumentCodeConfig(), ...record(sources.code) }; validateDocumentCodeConfig(block.code) }
        if (block.type === DocBlockType.Callout) { block.callout = { ...defaultDocumentCalloutConfig(), ...record(sources.callout) }; validateDocumentCalloutConfig(block.callout) }
        block.metadata = { ...block.metadata, documentStructuredTypeSources: sources }
        if (block.type === DocBlockType.Quote) initializeDocumentQuotePagination(block)
      }
    } else if (command.id === 'doc.command.unwrap-structured-block') {
      if (block.type === DocBlockType.Quote) { clearDocumentQuoteParagraphBorders(block); clearDocumentQuotePagination(block) }
      if (legacy) { block.type = 'paragraph'; delete block.metadata.codeBlock; delete block.metadata.quoteStyle }
      else {
        const container = findDocumentBlockContainer(candidate, block.id)!, children = block.children ?? block.columns!.columns.flatMap(column => column.blocks)
        if (!children.length) children.push(freshParagraph(candidate))
        remapControlsForUnwrap(candidate, block, children)
        container.splice(container.indexOf(block), 1, ...children)
        for (const child of children) affectedIds.add(child.id)
      }
    } else if (command.id === 'doc.command.remove-structured-block' || command.id === 'doc.command.delete-column-group') {
      const targets = textTargets(candidate), container = findDocumentBlockContainer(candidate, block.id)!, at = container.indexOf(block)
      const removed = removeBlockResources(candidate, [block])
      for (const id of removed) removedIds.add(id)
      container.splice(at, 1)
      let replacement: DocumentBlock | undefined
      if (!documentTextFieldParagraphs({ blocks: container }).length) {
        replacement = freshParagraph(candidate); container.splice(Math.min(at, container.length), 0, replacement)
      }
      const original = command.id === 'doc.command.delete-column-group' ? selectionInBlock(model, block) : currentSelection
      nextSelection = selectionAfterRemoval(candidate, targets, removed, original, replacement)
    } else if (command.id === 'doc.command.exit-structured-block') {
      const container = findDocumentBlockContainer(candidate, block.id)!, paragraph = freshParagraph(candidate)
      container.splice(container.indexOf(block) + 1, 0, paragraph); nextSelection = selectionInBlock(candidate, paragraph)
    } else if (command.id === 'doc.command.update-callout') {
      if (block.type !== DocBlockType.Callout) throw new TypeError('当前块不是 Callout。')
      block.callout = { ...block.callout!, ...command.patch }; validateDocumentCalloutConfig(block.callout)
      setStructuredTextColor(candidate, block, command.textColor)
    } else if (command.id === 'doc.command.update-quote-style') {
      setQuoteStyle(candidate, block, command.patch)
    } else if (command.id === 'doc.command.update-code-settings') {
      if (block.type !== DocBlockType.Code) throw new TypeError('当前块不是代码块。')
      block.code = { ...block.code!, ...command.patch }; validateDocumentCodeConfig(block.code)
    } else if (command.id === 'doc.command.set-code-font-family') {
      if (block.type !== DocBlockType.Code && !codeBlockData(block)) throw new TypeError('当前块不是代码块。')
      for (const id of setDocumentCodeFontFamily(candidate, block, command.fontFamily)) affectedIds.add(id)
    } else {
      if (block.type !== DocBlockType.Columns || !block.columns) throw new TypeError('当前块不是多栏组。')
      const group = block.columns
      if (command.id === 'doc.command.resize-column-group') {
        const ratios = command.widthRatios
        if (!Array.isArray(ratios) || ratios.length !== group.columns.length || group.columns.length < 2
          || group.columns.some((_, index) => !Number.isFinite(ratios[index]) || ratios[index]! <= 0)) throw new RangeError('栏宽比例需要逐栏提供正数。')
        if (group.columns.every((column, index) => column.widthRatio === ratios[index])) return currentSelection
        group.columns.forEach((column, index) => { column.widthRatio = ratios[index]! })
      } else if (command.id === 'doc.command.update-column-group') {
        Object.assign(group, command.patch ?? {})
        if (command.widthRatios && command.widthRatios.length !== group.columns.length || command.minWidths && command.minWidths.length !== group.columns.length) throw new RangeError('栏宽比例和最小宽度需要与当前栏数一致。')
        for (const [index, column] of group.columns.entries()) {
          if (command.widthRatios) column.widthRatio = command.widthRatios[index]!
          if (command.minWidths) { if (command.minWidths[index] === null) delete column.minWidth; else column.minWidth = command.minWidths[index]! }
        }
      } else if (command.id === 'doc.command.add-column') {
        if (group.columns.length >= DOCUMENT_COLUMN_GROUP_MAX_COLUMNS) throw new RangeError('多栏组最多包含 5 栏。')
        const native = 'columnGroupId' in command
        if (native && (!command.targetColumnId || !['left', 'right'].includes(command.position))) throw new RangeError('新增栏需要目标栏和左右方向。')
        const anchor = native ? command.targetColumnId : command.columnId
        const at = anchor === undefined ? group.columns.length - 1 : group.columns.findIndex(column => column.id === anchor)
        if (at < 0) throw new RangeError('目标栏已不存在。')
        const paragraph = freshParagraph(candidate), id = structureId(candidate, 'column', native ? command.columnId : command.newColumnId)
        group.columns.splice(at + (command.position === 'before' || command.position === 'left' ? 0 : 1), 0, { id, widthRatio: 1, blocks: [paragraph] })
        if (native) nextSelection = selectionInBlock(candidate, paragraph)
      } else if (command.id === 'doc.command.remove-column' || command.id === 'doc.command.delete-column') {
        const at = group.columns.findIndex(column => column.id === command.columnId)
        if (at < 0 || group.columns.length <= DOCUMENT_COLUMN_GROUP_MIN_COLUMNS) throw new RangeError('多栏组必须保留至少两栏；可以移除整个多栏容器。')
        const source = group.columns[at]!
        const keepContents = command.id === 'doc.command.remove-column' && command.keepContents !== false
        if (keepContents) {
          const destination = group.columns[at > 0 ? at - 1 : 1]!
          if (at > 0) destination.blocks.push(...source.blocks)
          else destination.blocks.unshift(...source.blocks)
        } else {
          const removed = removeBlockResources(candidate, source.blocks), targets = textTargets(candidate)
          for (const id of removed) removedIds.add(id)
          group.columns.splice(at, 1)
          const neighbour = group.columns[at] ?? group.columns[at - 1]!
          const first = documentTextFieldParagraphs({ blocks: neighbour.blocks })[0]?.block
          nextSelection = command.id === 'doc.command.delete-column' && first ? selectionInBlock(candidate, first)
            : selectionAfterRemoval(candidate, targets, removed, currentSelection)
        }
        if (keepContents) group.columns.splice(at, 1)
      } else if (command.id === 'doc.command.move-column') {
        const at = group.columns.findIndex(column => column.id === command.columnId)
        if (at < 0 || !Number.isSafeInteger(command.index) || command.index < 0 || command.index >= group.columns.length) throw new RangeError('栏移动位置无效。')
        const column = group.columns.splice(at, 1)[0]!; group.columns.splice(command.index, 0, column)
      } else if (command.id === 'doc.command.set-column-text') {
        if (typeof command.text !== 'string') throw new TypeError('栏内容必须为字符串。')
        const column = group.columns.find(column => column.id === command.columnId)
        if (!column) throw new RangeError('目标栏已不存在。')
        const text = command.text.replace(/\r\n?/g, '\n')
        if (column.blocks.every(isDocumentTextBlock) && column.blocks.map(block => runText(block.runs)).join('\n') === text) return currentSelection
        const targets = textTargets(candidate), removed = removeBlockResources(candidate, column.blocks)
        for (const id of removed) removedIds.add(id)
        column.blocks = text.split('\n').map(value => freshParagraph(candidate, value))
        nextSelection = selectionAfterRemoval(candidate, targets, removed, currentSelection, column.blocks[0])
      } else if (command.id === 'doc.command.insert-column-paragraph') {
        const column = group.columns.find(column => column.id === command.columnId)
        if (!column) throw new RangeError('目标栏已不存在。')
        const paragraphs = documentTextFieldParagraphs({ blocks: column.blocks })
        if (!Number.isSafeInteger(command.index) || command.index < 0 || command.index > paragraphs.length
          || command.text !== undefined && typeof command.text !== 'string') throw new RangeError('栏内段落位置无效。')
        const inserted = (command.text ?? '').replace(/\r\n?/g, '\n').split('\n').map(text => freshParagraph(candidate, text))
        if (command.paragraphId !== undefined) inserted[0]!.id = structureId(candidate, 'paragraph', command.paragraphId)
        const before = paragraphs[command.index]?.block
        if (before) {
          const container = findDocumentBlockContainer(candidate, before.id)!
          affectedIds.add(before.id); container.splice(container.indexOf(before), 0, ...inserted)
        } else column.blocks.push(...inserted)
        for (const paragraph of inserted) affectedIds.add(paragraph.id)
      }
      validateDocumentColumnGroup(group)
    }
  }
  reconcileDocumentQuotePagination(candidate)
  assertDocumentParagraphPaginationChangesEditable(model, candidate)
  removeDeletedDocumentRepeatingNoteScopes(model, candidate)
  if (removedIds.size) reconcileDocumentNotesAfterStructure(candidate, removedIds)
  const paragraphs = documentTextFieldParagraphs(candidate)
  const originalFields = new Map(documentTextFieldParagraphs(model).flatMap(paragraph => documentTextFields(paragraph.block).map(field => [field.id, { owner: paragraph.block.id, field }] as const)))
  const transformedFields = new Set(paragraphs.flatMap(paragraph => documentTextFields(paragraph.block).flatMap(field => {
    const original = originalFields.get(field.id)
    return original && (original.owner !== paragraph.block.id || JSON.stringify(original.field) !== JSON.stringify(field)) ? [field.id] : []
  })))
  const fields = planDocumentTableFieldAnchors(model, paragraphs, transformedFields)
  for (const paragraph of paragraphs) if (paragraph.block.metadata.documentTextFields !== undefined || fields.has(paragraph.block.id)) {
    setDocumentTextFields(paragraph.block, fields.get(paragraph.block.id) ?? [])
  }
  reconcileDocumentTocFieldParents(model, candidate); documentTextFieldRanges(candidate)
  for (const id of affectedIds) for (const ancestor of [...(documentBlockAncestry(model, id) ?? []), ...(documentBlockAncestry(candidate, id) ?? [])]) {
    const current = findDocumentBlock(candidate, ancestor.id)
    if (current) delete current.metadata.html
  }
  reconcileDocumentContentControlBlockEdits(model, candidate, { selection: currentSelection, absorbAdjacentInsertions: false })
  validateDocumentContentControlRanges(candidate); validateDocumentStoryBlocks(candidate.blocks)
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', [...permissionTargetsForChangedBlocks(model, candidate),
    ...[...affectedIds].flatMap(id => [...permissionTargetsForBlock(model, id), ...permissionTargetsForBlock(candidate, id)])])
  candidate.wordCount = textTargets(candidate).reduce((count, target) => count + runText(runsForTarget(candidate, target)).replace(/\s/g, '').length, 0)
  const tableSelection = rebaseDocumentTableViewSelection(model, candidate, nextSelection.tableSelection, removedIds.size > 0)
  Object.assign(model, candidate)
  return { anchor: clampPoint(candidate, nextSelection.anchor), focus: clampPoint(candidate, nextSelection.focus),
    ...(tableSelection ? { tableSelection } : {}) }
}
