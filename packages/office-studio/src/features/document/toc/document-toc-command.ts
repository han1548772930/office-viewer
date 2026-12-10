import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { blockAtPoint, collapsedSelection, selectionCollapsed, textTargets, type DocumentSelection } from '../model/document-model'
import { assertDocumentPermission, permissionTargetsForChangedBlocks, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentNoteMutationPermissionTargets } from '../permissions/document-note-permissions'
import { documentShapeMutationPermissionTargets } from '../shapes/document-shape-permissions'
import { assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import { documentFieldLocked, documentTextFieldParagraphs, documentTextFieldRangeIntersects, documentTextFieldRanges } from '../model/document-text-fields'
import { buildDocumentTocBlocks, collectDocumentTocHeadings, DEFAULT_DOCUMENT_TOC_OPTIONS, documentTocActionUnavailableReason, documentTocIdAtBlock,
  documentTocIdForSelection, documentTocBlocks, prepareDocumentTocDeletion, prepareDocumentTocFullUpdate, prepareDocumentTocPageNumberUpdate, supportsDocumentTableOfContents,
  documentTocShowsPageNumber, type DocumentTocAction, type DocumentTocHeading, type DocumentTocOptions, type DocumentTocPageNumbers, type DocumentTocPageLocations } from './document-toc'
import { documentTocMutationEntityIds, documentTocMutationModel, type DocumentTocMutationPlan } from './document-toc-edit'
import { normalizeDocumentTocSources } from './document-toc-sources'
import { assertDocumentTocPageLocations, documentTocPageResultField } from './document-toc-instructions'
import { documentTocNumberPictureSources } from './document-toc-number-picture-source'

export interface DocumentTocActionState { available: boolean; reason?: string }

/** Heading IDs identify paragraphs; cell permissions also need their owning table address. */
function headingPermissionTargets(model: DocumentModel, headings: readonly DocumentTocHeading[]) {
  const targets = new Map(textTargets(model).map(target => [target.cellBlockId ?? target.blockId, target]))
  return headings.flatMap(heading => {
    const target = targets.get(heading.paragraphId ?? heading.id)
    if (!target) throw new RangeError('目录标题的文本目标已不存在，请重新定位标题。')
    return [...permissionTargetsForSelection(model, collapsedSelection({ ...target, offset: heading.sourceOffset ?? 0 })),
      ...(heading.sourceFieldId ? [{ scope: 'entity' as const, id: heading.sourceFieldId }] : [])]
  })
}

export interface DocumentTocInsertionRequest extends Partial<DocumentTocOptions> {
  /** Automatic UI insertion supplies a localized title; custom/headless insertion can omit it. */
  title?: string
  /** Derived logical labels from the matching layout, never guessed physical indices. */
  pageNumbers?: DocumentTocPageNumbers
  pageLocations?: DocumentTocPageLocations
}

export function assertDocumentTocInsertionSelection(model: DocumentModel, selection: DocumentSelection, context: DocumentPermissionContext): void {
  if (!supportsDocumentTableOfContents(model)) throw new RangeError('当前文档模式尚未接入正文目录。')
  if (selection.tableSelection || !selectionCollapsed(selection)) {
    throw new RangeError('插入目录需要正文中的折叠文字选区。')
  }
  assertDocumentTextSelectionEditable(model, selection)
  const block = blockAtPoint(model, selection.focus)
  if (!block || !documentTextFieldParagraphs(model).some(paragraph => paragraph.block.id === block.id) || documentTocIdAtBlock(block)) throw new RangeError('目录不能插入现有目录或非文本对象中。')
  const paragraph = documentTextFieldParagraphs(model).find(candidate => candidate.block.id === block.id)
  const offset = paragraph && paragraph.absoluteStart + selection.focus.offset
  if (offset !== undefined && documentTextFieldRanges(model).some(range => documentFieldLocked(range.field)
    && documentTextFieldRangeIntersects(range, offset, offset))) throw new RangeError('目录不能插入锁定字段的结果内。')
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, selection))
}

export function documentTocInsertionState(model: DocumentModel, selection: DocumentSelection, context: DocumentPermissionContext): DocumentTocActionState {
  try {
    assertDocumentTocInsertionSelection(model, selection, context)
    return { available: true }
  } catch (error) { return { available: false, reason: error instanceof Error ? error.message : String(error) } }
}

/** UI and public commands use the same typed options, source permissions and builder. */
export function prepareDocumentTocInsertion(model: DocumentModel, selection: DocumentSelection, request: DocumentTocInsertionRequest,
  context: DocumentPermissionContext): DocumentBlock[] {
  assertDocumentTocInsertionSelection(model, selection, context)
  if (request.levels !== undefined && (typeof request.levels !== 'number' || !Number.isFinite(request.levels))
    || request.minimumLevel !== undefined && (typeof request.minimumLevel !== 'number' || !Number.isFinite(request.minimumLevel))
    || request.hiddenPageNumberLevels !== undefined && (!Array.isArray(request.hiddenPageNumberLevels) || request.hiddenPageNumberLevels.some(level => !Number.isInteger(level) || level < 1 || level > 9))
    || request.pageNumberSeparator !== undefined && (typeof request.pageNumberSeparator !== 'string' || request.pageNumberSeparator.length > 256 || /[\r\n\u0000]/.test(request.pageNumberSeparator))
    || request.preserveTabs !== undefined && typeof request.preserveTabs !== 'boolean'
    || request.showPageNumbers !== undefined && typeof request.showPageNumbers !== 'boolean'
    || request.rightAlignPageNumbers !== undefined && typeof request.rightAlignPageNumbers !== 'boolean'
    || request.tabLeader !== undefined && !['none', 'dots', 'dashes', 'underline'].includes(request.tabLeader)
    || request.format !== undefined && !['fromTemplate', 'classic', 'modern', 'simple'].includes(request.format)
    || request.title !== undefined && typeof request.title !== 'string') throw new TypeError('目录插入选项无效。')
  const options: DocumentTocOptions = { ...DEFAULT_DOCUMENT_TOC_OPTIONS,
    ...(request.levels === undefined ? {} : { levels: Math.min(9, Math.max(1, Math.trunc(request.levels))) }),
    ...(request.minimumLevel === undefined ? {} : { minimumLevel: Math.min(9, Math.max(1, Math.trunc(request.minimumLevel))) }),
    ...(request.hiddenPageNumberLevels === undefined ? {} : { hiddenPageNumberLevels: [...request.hiddenPageNumberLevels] }),
    ...(request.pageNumberSeparator === undefined ? {} : { pageNumberSeparator: request.pageNumberSeparator }),
    ...(request.preserveTabs === undefined ? {} : { preserveTabs: request.preserveTabs }),
    ...(request.showPageNumbers === undefined ? {} : { showPageNumbers: request.showPageNumbers }),
    ...(request.rightAlignPageNumbers === undefined ? {} : { rightAlignPageNumbers: request.rightAlignPageNumbers }),
    ...(request.tabLeader === undefined ? {} : { tabLeader: request.tabLeader }),
    ...(request.format === undefined ? {} : { format: request.format }) }
  if (request.sources !== undefined) options.sources = normalizeDocumentTocSources(request.sources)
  if (request.pageLocations !== undefined) assertDocumentTocPageLocations(request.pageLocations)
  options.levels = Math.max(options.minimumLevel ?? 1, options.levels)
  const labels = request.pageNumbers === undefined ? {} : request.pageNumbers
  if (!labels || typeof labels !== 'object' || Array.isArray(labels)
    || Object.values(labels).some(value => value !== undefined && (!Number.isSafeInteger(value) || value < 1))) throw new TypeError('目录布局页码无效。')
  const headings = collectDocumentTocHeadings(model, options.levels, options.minimumLevel, options.sources, options.preserveTabs)
  if (!headings.length) throw new RangeError('文档中没有可用于目录的标题。')
  assertDocumentPermission(model.permissionRules ?? [], context, 'view', headingPermissionTargets(model, headings))
  const pageNumbers = Object.fromEntries(headings.map(heading => [heading.id, documentTocShowsPageNumber(options, heading.level) && !heading.hidePageNumber && Object.hasOwn(labels, heading.id) ? labels[heading.id] : undefined]))
  const title = request.title?.trim() ?? ''
  return buildDocumentTocBlocks(model, options, pageNumbers, undefined, [], title, title.length > 0, request.pageLocations)
}

/** Menu, toolbar and commands prepare the same candidate and check the same ACLs. */
export function prepareDocumentTocAction(
  model: DocumentModel,
  selection: DocumentSelection,
  tocId: string,
  action: DocumentTocAction,
  pageNumbers: DocumentTocPageNumbers,
  context: DocumentPermissionContext,
  timestamp = Date.now(),
  preserveInputSelection = false,
  pageLocations: DocumentTocPageLocations = {},
): DocumentTocMutationPlan {
  if (!['pageNumbersOnly', 'all', 'delete'].includes(action)) throw new TypeError('目录操作无效。')
  if (!supportsDocumentTableOfContents(model)) throw new RangeError('当前文档模式尚未接入正文目录。')
  if (!preserveInputSelection && documentTocIdForSelection(model, selection) !== tocId) throw new RangeError('目录命令要求选区位于目标目录内。')
  assertDocumentTocPageLocations(pageLocations)
  const blocks = documentTocBlocks(model, tocId), targets = new Map(textTargets(model).map(target => [target.cellBlockId ?? target.blockId, target]))
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', blocks.flatMap(block => {
    const target = targets.get(block.id)
    if (!target) throw new RangeError('目录结果的文本目标已不存在。')
    return permissionTargetsForSelection(model, collapsedSelection({ ...target, offset: 0 }))
  }))
  if (action !== 'delete') {
    const metadata = blocks.map(block => block.metadata.documentToc as { options?: DocumentTocOptions; headingId?: string; native?: { pageHeadingIds?: Record<string, string> } } | undefined)
    const options = metadata.find(value => value?.options)?.options
    const pageSourceIds = new Set(metadata.flatMap(value => [...(value?.headingId ? [value.headingId] : []), ...Object.values(value?.native?.pageHeadingIds ?? {})]))
    const headings = options ? collectDocumentTocHeadings(model, options.levels, options.minimumLevel, options.sources, options.preserveTabs) : undefined
    if (headings) assertDocumentPermission(model.permissionRules ?? [], context, 'view', headingPermissionTargets(model,
      headings.filter(heading => action === 'all' || pageSourceIds.has(heading.id))))
    const ids = new Set(blocks.map(block => block.id))
    const surviving = action === 'all' && headings && options ? new Set(headings.filter(heading => !heading.hidePageNumber
      && documentTocShowsPageNumber(options, heading.level)).map(heading => heading.id)) : undefined
    const sources = documentTextFieldRanges(model).filter(range => ids.has(range.block.id) && documentTocPageResultField(range.field))
      .filter(range => {
        if (!surviving) return true
        const index = blocks.findIndex(block => block.id === range.block.id), owner = metadata[index]
        const heading = owner?.native?.pageHeadingIds?.[range.field.id] ?? owner?.headingId
        return heading !== undefined && surviving.has(heading)
      })
      .flatMap(range => documentTocNumberPictureSources(model, range.field))
    const sourceParagraphs = documentTextFieldParagraphs(model)
    assertDocumentPermission(model.permissionRules ?? [], context, 'view', sources.flatMap(source => [
      ...sourceParagraphs.filter(paragraph => paragraph.absoluteStart >= source.startParagraph.absoluteStart
        && paragraph.absoluteStart <= source.endParagraph.absoluteStart).flatMap(paragraph => {
        const target = targets.get(paragraph.block.id)
        if (!target) throw new RangeError('数字图片格式的编号来源目标已不存在。')
        return permissionTargetsForSelection(model, collapsedSelection({ ...target, offset: paragraph.block.id === source.block.id ? source.field.startOffset : 0 }))
      }), { scope: 'entity' as const, id: source.field.id },
    ]))
  }
  const plan = action === 'delete' ? prepareDocumentTocDeletion(model, tocId, selection, timestamp)
    : action === 'all' ? prepareDocumentTocFullUpdate(model, tocId, pageNumbers, selection, timestamp, pageLocations)
      : prepareDocumentTocPageNumberUpdate(model, tocId, pageNumbers, selection, timestamp, pageLocations)
  if (!plan) throw new RangeError(documentTocActionUnavailableReason(model, tocId, action, pageNumbers, pageLocations)
    ?? (action === 'pageNumbersOnly' ? '目录的布局页码尚未就绪，或原生页码范围尚未映射。' : '当前目录不能安全执行结构变更。'))
  if (action === 'pageNumbersOnly' && !plan.changed && plan.updatablePageFields === 0) throw new RangeError('目录中没有可更新的页码结果。')
  if (plan.changed) {
    const candidate = documentTocMutationModel(model, plan)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', [
      ...permissionTargetsForChangedBlocks(model, candidate),
      ...documentNoteMutationPermissionTargets(model, candidate),
      ...documentShapeMutationPermissionTargets(model, candidate),
      ...documentTocMutationEntityIds(model, plan).map(id => ({ scope: 'entity' as const, id })),
    ])
  }
  return plan
}

export function documentTocActionState(
  model: DocumentModel, selection: DocumentSelection, tocId: string, action: DocumentTocAction,
  pageNumbers: DocumentTocPageNumbers, context: DocumentPermissionContext,
  pageLocations: DocumentTocPageLocations = {},
): DocumentTocActionState {
  try {
    prepareDocumentTocAction(model, selection, tocId, action, pageNumbers, context, undefined, false, pageLocations)
    return { available: true }
  } catch (error) {
    return { available: false, reason: error instanceof Error ? error.message : String(error) }
  }
}
