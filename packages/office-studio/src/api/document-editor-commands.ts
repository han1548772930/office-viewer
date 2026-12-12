import type { DocumentModel } from '../domain/model.ts'
import { assertDocumentParagraphSpacingPosition } from '../features/document/model/document-paragraph-spacing'
import type { DocumentFieldCacheState } from '../features/document/services/document-field-open-refresh.ts'
import { editCodeBlockText } from '../features/document/code-blocks/code-blocks.ts'
import { documentListSelectionRanges, documentCommandSupportsListSelection, executeDocumentCommand, type DocumentCommand } from '../features/document/commands/document-commands.ts'
import { clampPoint, runText, runsForTarget, sameTarget, textTargets, type DocumentPoint, type DocumentSelection } from '../features/document/model/document-model.ts'
import { assertDocumentPermission, permissionTargetsForSelection, type DocumentPermissionContext } from '../features/document/permissions/document-permissions.ts'
import { assertDocumentTableViewSelectionShape, cloneDocumentSelection, resolveDocumentTableViewSelection } from '../features/document/model/document-table-selection.ts'
import type { DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host.ts'
import { applyDocumentBlockHostModel, documentModelForBlockHost, validateDocumentBlockHost } from '../features/document/services/document-block-host.ts'
import { cloneModel } from '../domain/serialization.ts'
import { normalizeDocumentTocSources } from '../features/document/toc/document-toc-sources.ts'
import { permissionTargetsForChangedBlocks } from '../features/document/permissions/document-permissions.ts'
import { documentContentControlCommandIsTextInput, documentContentControlCommandUsesWholeCellInput, prepareDocumentContentControlTextInputSelection,
  resolveDocumentContentControlTextInputId, synchronizeDocumentContentControlsAfterEdit } from '../features/document/services/content-control-editing.ts'
import { synchronizeDocumentContentControlBindings } from '../features/document/services/content-control-bindings.ts'
import { resolveDocumentTableCommandTarget, type DocumentTableCommand } from '../features/document/commands/table-commands.ts'
import { documentTableTextInputEdits } from '../features/document/commands/table-mutations.ts'
import { documentHyperlinks } from '../features/document/services/document-hyperlinks.ts'
import { prepareDocumentChartResourceEdit } from '../features/document/charts/document-chart-resources.ts'
import { documentShapeMutationPermissionTargets } from '../features/document/shapes/document-shape-permissions.ts'
import { documentParagraphBorderValue } from '../features/document/model/document-horizontal-line'
import { removeDeletedDocumentRepeatingNoteScopes } from '../features/document/services/repeating-content-control-copy'
import { reconcileDocumentNotesAfterStructure } from '../features/document/notes/document-notes'
import { assertDocumentTextCaseRequest } from '../features/document/services/document-text-case'
import { applyDocumentProtectedFormTextInput } from '../features/document/services/document-protected-form-input'
import { effectiveNativeDocumentProtectionMode } from '../features/document/model/document-review-protection'
import { assertDocumentFontSizeDirection } from '../features/document/model/document-font-size'
import { inheritDocumentRevisionTracking, transferDocumentRevisionTextEdits } from '../features/document/model/document-revisions'

export interface DocumentEditorCommandRequest {
  unitId: string
  command: DocumentCommand
  selection: DocumentSelection
  /** Global model commands can preserve a separate auxiliary caret. null
   * explicitly addresses the body; undefined retains command/session routing. */
  selectionHost?: DocumentAuxiliaryBlockHost | null
  /** Optional facade guard for content changes made by BeforeCommandExecute listeners. */
  expectedRevision?: number
  /** Reject a same-ID reopen or history reset even when the model revision matches. */
  expectedHistoryGeneration?: number
  inputGeneration?: number
}
export interface DocumentEditorCommandResult {
  /** Explicit false distinguishes a cancelled command from an accepted no-op. */
  accepted?: boolean
  changed: boolean
  selection: DocumentSelection
  inputChanged?: boolean
  /** False when navigation or another edit has superseded the returned selection. */
  selectionCurrent?: boolean
  modelRevision?: number
  /** Selection coordinates belong to this host when present. */
  host?: DocumentAuxiliaryBlockHost
  /** The returned caret belongs to the exact stored owner of this host. */
  stored?: true
  /** The committed on-open cache, captured before observers can close or replace
   * the document. Hosts use selectionCurrent before applying it to a view. */
  fieldCache?: DocumentFieldCacheState
}

export const DOCUMENT_EDITOR_COMMAND_LABELS: Record<Exclude<DocumentCommand['id'], 'doc.command.set-document-permission-rules'>, string> = {
  'docs-callout.command.reset-colors': '重置标注颜色',
  'docs-callout.command.set-text-color': '设置标注文字颜色',
  'docs-callout.command.update': '设置标注属性',
  'docs-callout.command.unwrap': '移除标注容器',
  'docs-callout.command.delete': '删除标注块和内容',
  'docs-quote.command.unwrap': '移除引用容器',
  'docs-quote.command.remove': '删除引用块和内容',
  'docs-quote.command.update-style': '设置引用样式',
  'docs-quote.command.insert-below': '在下方插入引用块',
  'docs-callout.command.insert-below': '在下方插入标注块',
  'docs-quote.command.insert': '插入或取消引用块',
  'docs-callout.command.insert': '插入或取消标注块',
  'docs-quote.command.exit': '退出引用块',
  'docs-quote.command.cancel-empty-paragraph': '取消引用段落边界',
  'docs-callout.command.cancel-empty-paragraph': '移除标注块后空段',
  'docs-callout.command.consume-boundary-delete': '保护标注块起点',
  'doc.command.insert-text': '输入文本',
  'doc.command.delete': '删除内容',
  'doc.command.format-text': '设置字符格式',
  'doc.command.set-proofing-language': '设置校对语言',
  'doc.command.change-font-size': '调整字号',
  'doc.command.change-text-case': '更改大小写',
  'docs.command.add-hyper-link': '插入链接',
  'docs.command.update-hyper-link': '修改链接',
  'docs.command.delete-hyper-link': '移除链接',
  'doc.command.add-bookmark': '添加书签',
  'doc.command.update-bookmark': '修改书签',
  'doc.command.remove-bookmark': '删除书签',
  'doc.command.apply-format-painter': '应用格式刷',
  'doc.command.clear-formatting': '清除格式',
  'doc.command.format-paragraph': '设置段落格式',
  'doc.command.change-paragraph-indent': '调整段落缩进',
  'doc.command.toggle-paragraph-spacing': '切换段落间距',
  'doc.command.set-paragraph-named-style': '设置段落样式',
  'doc.command.set-block-type': '设置段落类型',
  'doc.command.change-list-type': '设置列表样式',
  'doc.command.change-list-nesting-level': '调整列表级别',
  'doc.command.set-list-nesting-level': '更改列表级别',
  'docs-list.command.set-start-number': '设置列表起始编号',
  'docs-list.command.promote': '提升列表级别',
  'docs-list.command.demote': '降低列表级别',
  'docs-list.command.set-glyph-type': '设置编号格式',
  'docs-list.command.set-glyph-symbol': '设置项目符号',
  'docs-list.command.set-prefix-suffix': '设置编号前后缀',
  'doc.command.restart-list-numbering': '重新开始编号',
  'doc.command.continue-list-numbering': '继续编号',
  'doc.command.toggle-checklist-item': '切换清单状态',
  'doc.command.insert-paragraph': '插入独立段落',
  'doc.command.remove-paragraph': '删除独立段落',
  'doc.command.delete-public-range': '删除公开文档范围',
  'doc.command.insert-public-rule': '插入公开段落水平线',
  'doc.command.replace-public-range': '替换公开文档范围',
  'doc.command.insert-page-break': '插入分页符',
  'doc.command.insert-column-break': '插入分栏符',
  'doc.command.insert-section-break': '插入分节符',
  'doc.command.insert-table': '插入表格',
  'doc.command.create-table': '插入表格',
  'doc.command.insert-image': '插入图片',
  'doc.command.insert-chart': '插入图表',
  'doc.command.update-chart': '编辑图表',
  'doc.command.remove-chart': '删除图表',
  'doc.command.group-drawings': '组合绘图',
  'doc.command.ungroup-drawings': '取消绘图组合',
  'doc.command.remove-drawings': '删除绘图',
  'doc.command.transform-drawings': '变换绘图',
  'doc.command.arrange-drawings': '调整绘图层级',
  'doc.command.update-image': '编辑图片',
  'doc.command.replace-image': '替换图片',
  'doc.command.remove-image': '删除图片',
  'doc.command.reset-image-size': '重置图片尺寸',
  'doc.command.arrange-image': '调整图片层级',
  'doc.command.arrange-images': '调整多张图片层级',
  'doc.command.align-images': '对齐图片',
  'doc.command.transform-images': '变换图片',
  'doc.command.batch-images': '批量编辑图片',
  'doc.command.insert-divider': '插入分隔线',
  'doc.command.horizontal-line': '插入分隔线',
  'doc.command.insert-horizontal-line-bellow': '在段落下方插入分隔线',
  'doc.command.insert-latex-formula': '插入公式',
  'doc.command.update-latex-formula': '编辑公式',
  'doc.command.remove-latex-formula': '删除公式',
  'doc.command.replace-latex-formula-with-text': '将公式替换为文本',
  'doc.command.paste-blocks': '粘贴文档内容',
  'doc.command.insert-embedded-unit': '插入嵌入文档',
  'doc.command.table-tab': '跳转表格单元格',
  'doc.command.set-section-header-footer': '设置页眉页脚',
  'doc.command.set-section-setup': '设置节格式',
  'doc.command.set-document-watermarks': '设置文档作者水印',
  'doc.command.set-font-asset': '设置文档字体资源',
  'doc.command.remove-font-asset': '删除文档字体资源',
  'doc.command.insert-shape': '插入形状',
  'doc.command.update-shape-data': '设置形状',
  'doc.command.update-shape-placement': '设置形状位置与环绕',
  'doc.command.remove-shapes': '删除形状',
  'doc.command.arrange-shapes': '排列形状',
  'doc.command.smart-art': '编辑 SmartArt',
  'doc.command.convert-smart-art': '将 SmartArt 转换为形状',
  'docs.command.page-setup': '设置页面',
  'doc.command.refresh-header-footer-fields': '更新页眉页脚字段',
  'doc.command.update-selected-fields': '更新选中字段',
  'doc.command.insert-page-field': '插入页面域',
  'doc.command.insert-table-of-contents': '插入目录',
  'doc.command.set-heading-collapsed': '设置标题折叠',
  'doc.command.update-table-of-contents': '更新目录',
  'doc.command.delete-table-of-contents': '删除目录',
  'doc.command.table-insert-row': '插入表格行',
  'doc.command.table-insert-column': '插入表格列',
  'doc.command.table-delete-rows': '删除表格行',
  'doc.command.table-delete-columns': '删除表格列',
  'doc.command.table-delete': '删除表格',
  'doc.command.table-merge-cells': '合并表格单元格',
  'doc.command.table-unmerge-cells': '拆分表格单元格',
  'doc.command.table-move-rows': '移动表格行',
  'doc.command.table-move-columns': '移动表格列',
  'doc.command.table-move': '移动表格',
  'doc.command.table-resize-row': '设置表格行高',
  'doc.command.table-resize-column': '设置表格列宽',
  'doc.command.table-distribute-rows': '平均分布表格行',
  'doc.command.table-distribute-columns': '平均分布表格列',
  'doc.command.table-set-background': '设置表格背景',
  'doc.command.table-set-border': '设置表格边框',
  'doc.command.table-set-border-color': '设置表格边框颜色',
  'doc.command.table-set-border-width': '设置表格边框宽度',
  'doc.command.table-set-border-style': '设置表格边框样式',
  'doc.command.table-set-vertical-align': '设置单元格垂直对齐',
  'doc.command.table-set-text-align': '设置表格文字对齐',
  'doc.command.table-set-align': '设置整表对齐',
  'doc.command.table-set-cell-margin': '设置表格单元格边距',
  'doc.command.table-set-cell-text': '设置表格单元格文本',
  'doc.command.table-set-header-row-count': '设置表格表头行数',
  'doc.command.table-insert-title-row': '插入表格标题行',
  'doc.command.table-set-column-type': '设置表格列类型',
  'doc.command.table-sort': '排序表格',
  'doc.command.table-set-style': '设置表格样式',
  'doc.command.table-set-range-text': '编辑表格选区内容',
  'doc.command.wrap-structured-block': '包裹高级块',
  'doc.command.toggle-structured-block': '切换高级块',
  'doc.command.insert-structured-block': '插入高级块',
  'doc.command.unwrap-structured-block': '移除高级块容器',
  'doc.command.convert-structured-block': '转换高级块类型',
  'doc.command.remove-structured-block': '删除高级块和内容',
  'doc.command.exit-structured-block': '退出高级块',
  'doc.command.update-callout': '设置标注块',
  'doc.command.update-quote-style': '设置引用块样式',
  'doc.command.update-code-settings': '设置代码块',
  'doc.command.set-code-font-family': '设置代码块等宽字体',
  'doc.command.update-code-block': '编辑代码块',
  'doc.command.indent-code-block': '调整代码缩进',
  'doc.command.normalize-column-groups': '修复多栏组',
  'doc.command.menu-insert-column-group': '在目标后插入分栏',
  'doc.command.move-block': '移动段落或块',
  'doc.command.insert-column-group': '插入多栏组',
  'doc.command.wrap-column-group': '包裹多栏组',
  'doc.command.resize-column-group': '调整栏宽',
  'doc.command.delete-column': '删除栏和内容',
  'doc.command.delete-column-group': '删除多栏组和内容',
  'doc.command.update-column-group': '设置多栏组',
  'doc.command.add-column': '添加栏',
  'doc.command.remove-column': '删除栏',
  'doc.command.move-column': '移动栏',
  'doc.command.set-column-text': '设置栏内容',
  'doc.command.insert-column-paragraph': '插入栏内段落',
}

export function assertDocumentEditorCommandRequest(request: DocumentEditorCommandRequest, commandId: string): void {
  if (!request || typeof request !== 'object' || typeof request.unitId !== 'string' || !request.unitId
    || !request.command || typeof request.command !== 'object' || request.command.id !== commandId
    || !request.selection || typeof request.selection !== 'object') throw new TypeError('文档命令参数无效。')
  assertPoint(request.selection.anchor)
  assertPoint(request.selection.focus)
  if (request.command.preserveInputSelection !== undefined && typeof request.command.preserveInputSelection !== 'boolean') throw new TypeError('公开命令的输入保留标志无效。')
  if (request.command.id === 'doc.command.change-text-case') {
    assertDocumentTextCaseRequest(request.command)
  }
  if (request.command.id === 'doc.command.change-font-size') assertDocumentFontSizeDirection(request.command.direction)
  if (request.command.id === 'doc.command.toggle-paragraph-spacing') assertDocumentParagraphSpacingPosition(request.command.position)
  if (request.command.id === 'doc.command.insert-public-rule') {
    if (typeof request.command.paragraphId !== 'string' || !request.command.paragraphId.trim() || !request.command.border) throw new TypeError('公开水平线参数无效。')
    documentParagraphBorderValue(request.command.border)
    if (request.command.at) assertPoint(request.command.at)
    for (const id of [request.command.beforeBlockId, request.command.afterBlockId]) if (id !== undefined && (typeof id !== 'string' || !id.trim())) throw new TypeError('公开水平线结构位置无效。')
  }
  if (request.command.id === 'doc.command.insert-paragraph') {
    const command = request.command
    if (typeof command.text !== 'string' || !['start', 'end', 'before', 'after'].includes(command.placement)
      || (command.placement === 'before' || command.placement === 'after') && (typeof command.paragraphId !== 'string' || !command.paragraphId.trim())
      || (command.placement === 'start' || command.placement === 'end') && command.paragraphId !== undefined) throw new TypeError('独立段落插入参数无效。')
  }
  if (request.command.id === 'doc.command.remove-paragraph' && (typeof request.command.paragraphId !== 'string'
    || !request.command.paragraphId.trim() || typeof request.command.preserveTerminator !== 'boolean')) throw new TypeError('独立段落删除参数无效。')
  if (request.command.id === 'doc.command.toggle-checklist-item' && (typeof request.command.blockId !== 'string' || !request.command.blockId.trim()
    || request.command.checked !== undefined && typeof request.command.checked !== 'boolean')) throw new TypeError('任务段落参数无效。')
  if ((request.command.id === 'doc.command.horizontal-line' || request.command.id === 'doc.command.insert-divider'
    || request.command.id === 'doc.command.insert-horizontal-line-bellow') && request.command.afterBlockId !== undefined
    && (typeof request.command.afterBlockId !== 'string' || !request.command.afterBlockId.trim() || request.command.afterBlockId.length > 4096)) {
    throw new TypeError('分隔线插入位置无效。')
  }
  if (request.command.id === 'doc.command.insert-table-of-contents' || request.command.id === 'doc.command.update-table-of-contents') {
    if (request.command.id === 'doc.command.insert-table-of-contents' && request.command.sources !== undefined) normalizeDocumentTocSources(request.command.sources)
    const locations = request.command.pageLocations
    if (locations !== undefined && (!locations || typeof locations !== 'object' || Array.isArray(locations)
      || Object.keys(locations).length > 2_000_000 || Object.entries(locations).some(([id, value]) => !id || !value
        || !Number.isSafeInteger(value.pageIndex) || value.pageIndex < 0 || !Number.isSafeInteger(value.pageNumber) || value.pageNumber < 1
        || !Number.isSafeInteger(value.position) || value.position < 0))) throw new TypeError('目录页面位置映射无效。')
  }
  if (request.command.host) validateDocumentBlockHost(request.command.host)
  if (request.selectionHost !== undefined && request.selectionHost !== null) validateDocumentBlockHost(request.selectionHost)
  if (request.command.activeContentControlId !== undefined && (typeof request.command.activeContentControlId !== 'string'
    || !request.command.activeContentControlId.trim())) throw new TypeError('内容控件输入标识无效。')
  if (request.selection.tableSelection !== undefined) assertDocumentTableViewSelectionShape(request.selection.tableSelection)
  if (request.expectedRevision !== undefined && (!Number.isSafeInteger(request.expectedRevision) || request.expectedRevision < 0)
    || request.expectedHistoryGeneration !== undefined && (!Number.isSafeInteger(request.expectedHistoryGeneration) || request.expectedHistoryGeneration < 1)
    || request.inputGeneration !== undefined && (!Number.isSafeInteger(request.inputGeneration) || request.inputGeneration < 1)) {
    throw new TypeError('文档输入版本无效。')
  }
}

function assertPoint(point: DocumentPoint): void {
  if (!point || typeof point !== 'object' || typeof point.blockId !== 'string' || !point.blockId
    || !Number.isSafeInteger(point.offset) || point.offset < 0
    || point.row !== undefined && (!Number.isSafeInteger(point.row) || point.row < 0)
    || point.col !== undefined && (!Number.isSafeInteger(point.col) || point.col < 0 || point.row === undefined)
    || point.cellBlockId !== undefined && typeof point.cellBlockId !== 'string'
    || point.pageAffinity !== undefined && (!Number.isSafeInteger(point.pageAffinity) || point.pageAffinity < 0)
    || point.bidiAffinity !== undefined && point.bidiAffinity !== 'leading' && point.bidiAffinity !== 'trailing') throw new TypeError('文档选区坐标无效。')
}

export function assertDocumentSelectionCoordinates(selection: DocumentSelection): void {
  if (!selection || typeof selection !== 'object' || Array.isArray(selection)) throw new TypeError('文档选区无效。')
  assertPoint(selection.anchor)
  assertPoint(selection.focus)
  if (selection.tableSelection !== undefined) assertDocumentTableViewSelectionShape(selection.tableSelection)
}

function modelPoint(model: DocumentModel, point: DocumentPoint): DocumentPoint {
  const normalized = clampPoint(model, point)
  if (normalized.blockId !== point.blockId || point.row !== undefined && normalized.row !== point.row
    || point.col !== undefined && normalized.col !== point.col
    || point.cellBlockId !== undefined && normalized.cellBlockId !== point.cellBlockId
    || normalized.offset !== point.offset) throw new RangeError('文档选区指向的内容或文字位置已不存在。')
  return normalized
}

export function resolveDocumentEditorSelection(model: DocumentModel, selection: DocumentSelection, host?: DocumentAuxiliaryBlockHost): DocumentSelection {
  if (host) model = documentModelForBlockHost(model, host)
  if (!selection || typeof selection !== 'object') throw new TypeError('文档选区无效。')
  assertPoint(selection.anchor)
  assertPoint(selection.focus)
  return { anchor: modelPoint(model, selection.anchor), focus: modelPoint(model, selection.focus),
    ...(selection.tableSelection ? { tableSelection: resolveDocumentTableViewSelection(model, selection.tableSelection) } : {}) }
}

function tableTextInputCommand(command: DocumentCommand, selection: DocumentSelection):
  Extract<DocumentTableCommand, { id: 'doc.command.table-set-cell-text' | 'doc.command.table-set-range-text' }> | undefined {
  if (command.id === 'doc.command.table-set-cell-text' || command.id === 'doc.command.table-set-range-text') return command
  if (!selection.tableSelection || !documentContentControlCommandUsesWholeCellInput(command, selection)
    || command.id !== 'doc.command.insert-text' && command.id !== 'doc.command.delete') return undefined
  return { id: 'doc.command.table-set-range-text', tableId: selection.tableSelection.tableId, range: selection.tableSelection.range,
    mode: command.id === 'doc.command.delete' || !command.text ? 'clear' : 'replace',
    ...(command.id === 'doc.command.insert-text' ? { text: command.text, marks: command.marks } : {}) }
}

/** One editor transaction. Resolve membership once before replacements can change
 * numbering, then work backwards so later paste fragments do not move earlier targets. */
function applyListRangeEdit(model: DocumentModel, request: DocumentEditorCommandRequest, context: DocumentPermissionContext): DocumentSelection {
  const { listSelection, activeContentControlId, ...single } = request.command
  if (!listSelection || typeof listSelection.markerBlockId !== 'string' || !documentCommandSupportsListSelection(request.command)
    || request.selection.tableSelection || request.command.preserveInputSelection || effectiveNativeDocumentProtectionMode(model) === 'forms') {
    throw new RangeError('当前命令或内容区不能处理列表多选区。')
  }
  const scoped = single.host ? documentModelForBlockHost(model, single.host) : model
  const ranges = documentListSelectionRanges(scoped, listSelection, context)
  const primary = ranges[ranges.length - 1]
  if (!primary || !sameTarget(primary.anchor, request.selection.anchor) || !sameTarget(primary.focus, request.selection.focus)
    || primary.anchor.offset !== request.selection.anchor.offset || primary.focus.offset !== request.selection.focus.offset) {
    throw new RangeError('活动列表选区已变化。')
  }
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', ranges.flatMap(range => permissionTargetsForSelection(scoped, range)))
  const candidate = cloneModel(model)
  inheritDocumentRevisionTracking(model, candidate)
  let next = cloneDocumentSelection(primary)
  for (let index = ranges.length - 1; index >= 0; index--) {
    const selection = ranges[index]!
    // A zero-length paragraph member has no selected character. Backspace and
    // Delete must not consume its list marker or merge its neighbours.
    if (selection.focus.offset === 0 && (single.id === 'doc.command.delete' || single.id === 'doc.command.insert-text' && !single.text)) continue
    const command: DocumentCommand = { ...single, ...(selection === primary && activeContentControlId ? { activeContentControlId } : {}) }
    const changed = applyDocumentEditorCommand(candidate, { ...request, command, selection }, context)
    if (selection === primary) next = changed
  }
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
  const result = resolveDocumentEditorSelection(candidate, next, single.host)
  Object.assign(model, candidate)
  transferDocumentRevisionTextEdits(candidate, model)
  return result
}

/** Both UI and facade commands edit a transaction draft with the same logical selection. */
export function applyDocumentEditorCommand(model: DocumentModel, request: DocumentEditorCommandRequest, permissionContext: DocumentPermissionContext): DocumentSelection {
  if (request.command.listSelection !== undefined) return applyListRangeEdit(model, request, permissionContext)
  if (effectiveNativeDocumentProtectionMode(model) === 'forms' && (request.command.id === 'doc.command.insert-text' || request.command.id === 'doc.command.delete')) {
    const { host } = request.command
    return applyDocumentProtectedFormTextInput(model, resolveDocumentEditorSelection(model, request.selection, host), request.command, permissionContext, host)
  }
  if (request.command.id === 'docs.command.page-setup' || request.command.id === 'doc.command.set-document-watermarks'
    || ['doc.command.add-bookmark', 'doc.command.update-bookmark', 'doc.command.remove-bookmark'].includes(request.command.id)) {
    executeDocumentCommand(model, request.selection, request.command, permissionContext)
    return cloneDocumentSelection(request.selection)
  }
  const hyperlink = request.command.id === 'docs.command.update-hyper-link'
    ? documentHyperlinks(request.command.host ? documentModelForBlockHost(model, request.command.host) : model)
      .find(link => request.command.id === 'docs.command.update-hyper-link' && link.id === request.command.linkId) : undefined
  if (!documentContentControlCommandIsTextInput(request.command)
    || request.command.id === 'docs.command.update-hyper-link' && request.command.label === hyperlink?.label
    || !model.contentControls?.length && request.command.activeContentControlId === undefined) {
    const before = cloneModel(model), candidate = cloneModel(model)
    inheritDocumentRevisionTracking(model, candidate)
    const next = applyDocumentEditorCommandMutation(candidate, request, permissionContext)
    const publicStructureEdit = request.command.id === 'doc.command.insert-paragraph' || request.command.id === 'doc.command.remove-paragraph'
      || request.command.id === 'doc.command.delete-public-range' || request.command.id === 'doc.command.insert-public-rule' || request.command.id === 'doc.command.replace-public-range'
    if (publicStructureEdit) {
      // The auxiliary host has already been applied. Inspect the complete
      // original tree before orphan pruning so locked note bodies reject the
      // entire edit, including nested notes, controls and comment anchors.
      removeDeletedDocumentRepeatingNoteScopes(before, candidate)
      reconcileDocumentNotesAfterStructure(candidate, new Set())
    }
    const editResult = publicStructureEdit && before.contentControls?.length
      ? synchronizeDocumentContentControlsAfterEdit(before, candidate, { origin: 'text-input' }) : undefined
    const bindings = editResult ? synchronizeDocumentContentControlBindings(before, candidate,
      { selection: next, host: request.command.host, editResult, permissionContext }) : undefined
    prepareDocumentChartResourceEdit(before, candidate, request.command.id === 'doc.command.update-chart' ? request.command.dataEditMode : undefined)
    assertDocumentPermission(model.permissionRules ?? [], permissionContext, 'edit', [
      ...(publicStructureEdit ? permissionTargetsForChangedBlocks(before, candidate) : []), ...documentShapeMutationPermissionTargets(before, candidate),
    ])
    Object.assign(model, candidate)
    transferDocumentRevisionTextEdits(candidate, model)
    return bindings?.selection ?? next
  }
  const before = cloneModel(model), candidate = cloneModel(model)
  inheritDocumentRevisionTracking(model, candidate)
  const scoped = request.command.host ? documentModelForBlockHost(candidate, request.command.host, true) : candidate
  const source = resolveDocumentEditorSelection(scoped, hyperlink?.selection ?? request.selection)
  const tableCommand = tableTextInputCommand(request.command, source)
  if (tableCommand && request.command.activeContentControlId !== undefined) throw new RangeError('表格整格输入不能使用内容控件内部编辑身份。')
  const inputControlId = tableCommand ? undefined : resolveDocumentContentControlTextInputId(scoped, source, request.command.activeContentControlId)
  const originTextEdits = tableCommand ? documentTableTextInputEdits(scoped, tableCommand,
    resolveDocumentTableCommandTarget(scoped, source, tableCommand)) : undefined
  const emptyInput = request.command.id === 'doc.command.insert-text' && request.command.text === ''
    && sameTarget(source.anchor, source.focus) && source.anchor.offset === source.focus.offset
    || request.command.id === 'doc.command.paste-blocks' && request.command.blocks.length === 0
  const selection = emptyInput || tableCommand ? source : prepareDocumentContentControlTextInputSelection(scoped, source, { controlId: inputControlId })
  const nextSelection = applyDocumentEditorCommandMutation(candidate, { ...request, selection,
    command: { ...request.command, activeContentControlId: inputControlId } }, permissionContext)
  const editResult = synchronizeDocumentContentControlsAfterEdit(before, candidate, { origin: 'text-input', selection, activeControlId: inputControlId })
  const bindings = synchronizeDocumentContentControlBindings(before, candidate, { sourceSelection: selection, selection: nextSelection,
    host: request.command.host, activeControlId: inputControlId, originTextEdits, editResult, permissionContext })
  prepareDocumentChartResourceEdit(before, candidate)
  assertDocumentPermission(model.permissionRules ?? [], permissionContext, 'edit', [...permissionTargetsForChangedBlocks(model, candidate), ...documentShapeMutationPermissionTargets(before, candidate)])
  Object.assign(model, candidate)
  transferDocumentRevisionTextEdits(candidate, model)
  return bindings.selection ?? nextSelection
}

function applyDocumentEditorCommandMutation(model: DocumentModel, request: DocumentEditorCommandRequest, permissionContext: DocumentPermissionContext): DocumentSelection {
  const host = request.command.host
  const isolated = host ? cloneModel(model) : model
  inheritDocumentRevisionTracking(model, isolated)
  const scoped = host ? documentModelForBlockHost(isolated, host, true) : model
  const selection = (request.command.id === 'doc.command.insert-paragraph' || request.command.id === 'doc.command.insert-public-rule' || request.command.id === 'doc.command.replace-public-range') && !scoped.blocks.length
    ? cloneDocumentSelection(request.selection) : resolveDocumentEditorSelection(scoped, request.selection)
  let codeSelection: DocumentSelection | undefined
  if (!selection.tableSelection && (request.command.id === 'doc.command.insert-text' || request.command.id === 'doc.command.delete')) {
    assertDocumentPermission(model.permissionRules ?? [], permissionContext, 'edit', permissionTargetsForSelection(scoped, selection))
    codeSelection = request.command.id === 'doc.command.insert-text'
      ? editCodeBlockText(scoped, selection, { text: request.command.text, marks: request.command.marks }, { activeControlId: request.command.activeContentControlId })
      : editCodeBlockText(scoped, selection, { deleteDirection: request.command.direction }, { activeControlId: request.command.activeContentControlId })
  }
  if (codeSelection && host) {
    const candidate = cloneModel(model)
    applyDocumentBlockHostModel(candidate, host, scoped)
    assertDocumentPermission(model.permissionRules ?? [], permissionContext, 'edit', permissionTargetsForChangedBlocks(model, candidate))
    Object.assign(model, candidate)
    transferDocumentRevisionTextEdits(candidate, model)
  }
  const nextSelection = codeSelection ?? executeDocumentCommand(model, selection, request.command, permissionContext)
  model.wordCount = textTargets(model).reduce((count, target) => count + runText(runsForTarget(model, target)).replace(/\s/g, '').length, 0)
  const tableMutation = request.command.id.startsWith('doc.command.table-') && request.command.id !== 'doc.command.table-tab'
    || !!selection.tableSelection && ['doc.command.insert-text', 'doc.command.delete'].includes(request.command.id)
  const affinity = (point: DocumentPoint): DocumentPoint => !tableMutation && point.pageAffinity === undefined && selection.focus.pageAffinity !== undefined && sameTarget(point, selection.focus)
    ? { ...point, pageAffinity: selection.focus.pageAffinity } : point
  return { ...cloneDocumentSelection(nextSelection), anchor: affinity(nextSelection.anchor), focus: affinity(nextSelection.focus) }
}
