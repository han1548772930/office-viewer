import { documentNextWordBoundaryOffset } from '../model/document-word-boundary'
import { DocBlockType, DocControlType, DocHostKind } from '../../../domain/document-kinds'
import { documentListMarkerCommand, documentListMarkerDefinition, documentListStartCommand, type DocumentListStartCommand, type DocumentListRangeRequest, type DocumentListMarkerCommand, type DocumentListMarkerMode } from './document-list-marker'
import { documentRunProofingMetadata, validatedDocumentProofingLanguage, type DocumentProofingLanguage } from '../spelling/document-proofing-language'
import type { DocumentBlock, DocumentModel, DocumentPageField, DocumentPermissionRule, DocumentSectionBreakType } from '../../../domain/model'
import { getDocumentContentControls, transformContentControlsForBlockEdit, validateDocumentContentControlRanges, type ContentControlRangeEditOptions } from '../services/content-controls'
import { reconcileDocumentContentControlBlockEdits } from '../model/content-control-block-edits'
import { transformDocumentCommentAnchorsForTextEdit } from '../comments/document-comment-anchors'
import { executeDocumentTableCommand, type DocumentTableCommand } from './table-commands'
import { isDocumentTableCommand } from './table-command-types'
import type { DocumentTableCreateCommand, DocumentTableInsertCommand } from './table-command-types'
import { createDocumentTableBlock } from './table-insertion'
import { documentPointAtClampedBodyOffset, insertDocumentBlocksAtPoint } from '../services/document-block-insertion'
import { reconcileDocumentTableAnchors } from '../services/document-table-anchors'
import { documentTableSelectionForCell, prepareDocumentTablePasteMutation } from './table-mutations'
import { copyDocumentBlocksForPaste } from '../services/document-block-paste'
import { OFFICE_EMBEDDED_DOC_BLOCK, readOfficeEmbeddedAnchor, readOfficeEmbeddedDocBlock, type OfficeEmbeddedAnchor } from '../../../domain/office-embedded-anchor'
import { documentEmbeddedTextSelection,
  hasDocumentEmbeddedBlocks, reconcileDocumentEmbeddedEdits } from '../services/document-embedded-edits'
import { documentTableGrid } from '../model/document-table-grid'
import { documentTableCellBlocks } from '../model/document-table-continuations'
import { createDocumentTableViewSelection, documentTableDescendantIds, documentTableSelectedTextTargets } from '../model/document-table-selection'
import { applySectionHeaderFooter, insertSectionPageField, sectionIdForBlock, type SectionHeaderFooterPatch } from '../services/section-header-footer'
import { applyDocumentParagraphStylePatch, applyDocumentSectionSetupPatch, documentSectionSetup, prepareDocumentPageSetup, type DocumentPageSetupRequest, type DocumentParagraphStylePatch, type DocumentSectionSetupPatch } from '../services/document-settings'
import { applyDocumentTocMutation, applyDocumentTocPageNumberUpdate, documentTocIdAtBlock, type DocumentTocPageNumbers, type DocumentTocPageLocations, type DocumentTocUpdateMode } from '../toc/document-toc'
import { prepareDocumentTocAction, prepareDocumentTocInsertion, type DocumentTocInsertionRequest } from '../toc/document-toc-command'
import { ensureDocumentTocSourceBookmarks } from '../toc/document-toc-source-bookmarks'
import { documentTocMutationEntityIds } from '../toc/document-toc-edit'
import { documentHeadingExpansionForEdit, setDocumentHeadingCollapsed } from '../headings/heading-collapse'
import { assertDocumentPermission, canManageDocumentPermissions, permissionTargetsForChangedBlocks, permissionTargetsForChangedStories, permissionTargetsForSelection, resolveDocumentPermission, validateDocumentPermissionRules, type DocumentPermissionContext } from '../permissions/document-permissions'
import { cloneModel } from '../../../domain/serialization'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../services/document-block-host'
import { assertDocumentStoryLocksPreserved } from '../services/document-story-locks'
import { resolveSectionHeaderFooter } from '../services/section-header-footer'
import { applyPainterParagraph, documentPainterTarget, type DocumentPainterFormat } from '../services/document-format-painter'
import { applyDocumentClearFormatting, applyDocumentStoryClearFormatting, prepareDocumentClearFormatting } from '../services/document-clear-formatting'
import type { DocumentStoryRange } from '../model/document-story'
import type { DocumentStoryInputCommit } from '../model/document-input-session'
import { selectionFontPatch } from '../model/document-font'
import { assertDocumentFontSizeDirection, documentFontSizePatch, documentFontSizeSelection, type DocumentFontSizeDirection } from '../model/document-font-size'
import { documentNextParagraphIndent } from '../model/document-paragraph-indent'
import { assertDocumentParagraphSpacingPosition, documentToggleParagraphSpacingPatch, type DocumentParagraphSpacingPosition } from '../model/document-paragraph-spacing'
export { DOCUMENT_PARAGRAPH_INDENT_STEP } from '../model/document-paragraph-indent'
import { formatDocumentRunRange, validateDocumentRunPatch } from '../model/document-run-range'
import { applyDocumentStoryTextFormatting, applyDocumentStoryFontSizeChange } from '../services/document-story-formatting'
import { prepareDocumentStoryFieldRefresh, type DocumentStoryFieldRefreshRequest } from '../services/document-story-fields'
import { assertDocumentParagraphPaginationChangesEditable, assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import { hasManagedDocumentQuotePagination, reconcileDocumentQuotePagination } from '../model/document-paragraph-pagination'
import { applyListNestingLevel, blockListLevel, blockListPreset, formatListOrdinal, isListPreset, listKind, presetNumberingDefinition, type ListKind, type ListPreset } from '../model/document-lists'
import { blockHasNumbering, blockNumberingDefinition, blockNumberingId, blockNumberingLevelIndex, clearBlockNumbering, cloneNumberingDefinition, consecutiveNumberingGroup, copyBlockNumbering, numberingDefinitionFromParts, numberingRecord } from '../model/document-numbering'
import { officeNumberingPrefixLength } from '../model/document-office-numbering-marker'
import { documentTextFieldRanges, documentTextFields, insertDocumentTextFields, transformDocumentTextFieldsForBlockEdit, transformDocumentTextFieldsForBlockRangeEdit } from '../model/document-text-fields'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { inheritDocumentRevisionTracking, transferDocumentRevisionTextEdits } from '../model/document-revisions'
import { documentDecoratedBoundaryCommand, executeDocumentStructureCommand, isDocumentStructureCommand, type DocumentStructureCommand } from './document-structure-commands'
import { documentBlockChildContainers, isDocumentStructuredBlock } from '../model/document-structural-blocks'
import { codeBlockData, exitCodeBlock, updateCodeBlockWithSelection } from '../code-blocks/code-blocks'
import { executeDocumentLatexCommand, isDocumentLatexCommand, type DocumentLatexCommand } from './document-latex-commands'
import { executeDocumentImageCommand, isDocumentImageCommand, type DocumentImageCommand } from './document-image-commands'
import { executeDocumentShapeCommand, isDocumentShapeCommand, type DocumentShapeCommand } from './document-shape-commands'
import {executeDocumentChartCommand,isDocumentChartCommand,type DocumentChartCommand} from './document-chart-commands'
import {documentChartAtom,reconcileDocumentChartsAfterTextEdit} from '../charts/document-chart-model'
import {executeDocumentDrawingCommand,isDocumentDrawingCommand,type DocumentDrawingCommand} from './document-drawing-commands'
import { documentShapeAtom, reconcileDocumentShapesAfterTextEdit } from '../shapes/document-shape-anchors'
import { documentShapeMutationPermissionTargets } from '../shapes/document-shape-permissions'
import { documentImageEntries, normalizeDocumentImage } from '../images/document-image-model'
import { DOCUMENT_IMAGE_ATOM, documentImageAtom, setDocumentImageAtom } from '../images/document-image-atom'
import { synchronizeDocumentPictureControlImages } from '../services/document-image-controls'
import { executeDocumentHyperlinkCommand, isDocumentHyperlinkCommand, type DocumentHyperlinkCommand } from '../services/document-hyperlinks'
import { DOCUMENT_HORIZONTAL_LINE_BORDER } from '../model/document-horizontal-line'
import { insertDocumentHorizontalLineAfter } from '../services/document-horizontal-line-insertion'
import { insertDocumentIndependentParagraph, removeDocumentIndependentParagraph, updateDocumentTaskParagraphSource, type DocumentParagraphInsertion } from '../services/document-paragraph-mutations'
import { deleteDocumentPublicRangePlan, type DocumentPublicRangeDeletePlan } from '../services/document-public-range-mutation'
import { getDocumentSectionPermissionObjectId } from '../permissions/document-permission-object-id'
import { documentPublicSectionId } from '../model/document-public-section-id'
import { insertDocumentPublicHorizontalRule, type DocumentHorizontalRuleInsert } from '../services/document-horizontal-rule-api'
import { replaceDocumentPublicText, type DocumentPublicTextMutation } from '../services/document-public-text-mutation'
import { documentBookmarkMetadata } from '../model/document-bookmark-anchors'
import { reconcileDocumentBookmarkStructures } from '../services/document-bookmark-structures'
import { executeDocumentBookmarkCommand, isDocumentBookmarkCommand, type DocumentBookmarkCommand } from '../services/document-bookmarks'
import { takeDocumentPasteBookmarks, publishDocumentPasteBookmarks } from '../services/document-bookmark-paste'
import { DOCUMENT_WATERMARK_COMMAND, reconcileDocumentWatermarkSections, setDocumentWatermarks, type DocumentWatermarkCommand } from '../watermark/document-watermark'
import { reconcileDocumentWatermarkPlacementSources } from '../watermark/document-watermark-placement'
import { executeDocumentFontCommand, isDocumentFontCommand, type DocumentFontCommand } from './document-font-commands'
import { applyDocumentInputAutoFormat, type DocumentInputAutoFormatTrigger } from '../services/document-input-auto-format'
import { replaceSelectionText } from '../services/document-text-replacement'
import { changeDocumentTextCase, type DocumentTextCaseRequest } from '../services/document-text-case'
export { replaceSelectionText } from '../services/document-text-replacement'
export { blockAtPoint } from '../model/document-model'
import {
  DOCUMENT_NAMED_PARAGRAPH_STYLES, applyNamedParagraphStyle, applyRunPatch, blockAtPoint, clampPoint, collapsedSelection, createParagraph, createRun, documentId, documentRunFormatPatch,
  marksAtPoint, orderedSelection, runText, runsForTarget, sameTarget, selectionCollapsed,
  setTargetRuns, sliceRuns, tableForBlock, textTargets, findDocumentBlock, findDocumentBlockContainer,
  type DocumentImage, type DocumentNamedParagraphStyle, type DocumentPoint, type DocumentRun, type DocumentSelection, type RunPatch, type TextTarget,
} from '../model/document-model'

export type DocumentBodyCommand =
  | DocumentListMarkerCommand
  | DocumentListStartCommand
  | DocumentTableCommand
  | DocumentStructureCommand
  | DocumentLatexCommand
  | DocumentImageCommand
  | DocumentShapeCommand
  | DocumentChartCommand
  | DocumentDrawingCommand
  | DocumentHyperlinkCommand
  | DocumentBookmarkCommand
  | DocumentWatermarkCommand
  | DocumentFontCommand
  | { id: 'doc.command.insert-text'; text: string; marks?: RunPatch; autoFormat?: DocumentInputAutoFormatTrigger }
  | { id: 'doc.command.delete'; direction: -1 | 1; granularity?: 'character' | 'word' }
  | { id: 'doc.command.format-text'; patch: RunPatch; clearFields?: Array<'color' | 'highlight'>; story?: DocumentStoryRange }
  | { id: 'doc.command.set-proofing-language'; proofing: DocumentProofingLanguage }
  | { id: 'doc.command.change-font-size'; direction: DocumentFontSizeDirection; story?: DocumentStoryRange }
  | ({ id: 'doc.command.change-text-case' } & DocumentTextCaseRequest)
  | { id: 'doc.command.apply-format-painter'; format: DocumentPainterFormat }
  | { id: 'doc.command.clear-formatting'; story?: DocumentStoryRange }
  | { id: 'doc.command.format-paragraph'; patch: DocumentParagraphStylePatch }
  | { id: 'doc.command.change-paragraph-indent'; direction: -1 | 1 }
  | { id: 'doc.command.toggle-paragraph-spacing'; position: DocumentParagraphSpacingPosition }
  | { id: 'doc.command.set-paragraph-named-style'; namedStyle: DocumentNamedParagraphStyle; tableScope?: 'top-left' }
  | { id: 'doc.command.set-block-type'; type: DocumentBlock['type']; level?: number; tableScope?: 'top-left' }
  | { id: 'doc.command.change-list-type'; listType: ListPreset }
  | { id: 'doc.command.change-list-nesting-level'; direction: -1 | 1 }
  | { id: 'doc.command.set-list-nesting-level'; level: number }
  | { id: 'doc.command.restart-list-numbering'; start?: number; markerBlockId?: string }
  | { id: 'doc.command.continue-list-numbering'; markerBlockId?: string }
  | { id: 'doc.command.toggle-checklist-item'; blockId: string; checked?: boolean }
  | ({ id: 'doc.command.insert-paragraph'; text: string } & DocumentParagraphInsertion)
  | { id: 'doc.command.remove-paragraph'; paragraphId: string; preserveTerminator: boolean }
  | { id: 'doc.command.delete-public-range'; plan: DocumentPublicRangeDeletePlan }
  | ({ id: 'doc.command.insert-public-rule' } & DocumentHorizontalRuleInsert)
  | ({ id: 'doc.command.replace-public-range' } & DocumentPublicTextMutation)
  | { id: 'doc.command.insert-page-break' }
  | { id: 'doc.command.insert-column-break' }
  | { id: 'doc.command.insert-section-break'; type: DocumentSectionBreakType }
  | DocumentTableInsertCommand
  | DocumentTableCreateCommand
  | { id: 'doc.command.insert-image'; image: DocumentImage; imageId?: string; paragraphMenuPlacement?: 'below' }
  | { id: 'doc.command.insert-divider'; afterBlockId?: string }
  | { id: 'doc.command.horizontal-line'; afterBlockId?: string }
  | { id: 'doc.command.insert-horizontal-line-bellow'; afterBlockId?: string }
  | { id: 'doc.command.paste-blocks'; blocks: DocumentBlock[]; tablePasteMode?: 'source' | 'destination'; isolateNumbering?: boolean }
  | { id: 'doc.command.insert-embedded-unit'; blockId: string; anchor: OfficeEmbeddedAnchor }
  | { id: 'doc.command.table-tab'; direction: -1 | 1 }
  | { id: 'doc.command.set-section-header-footer'; sectionId: string; patch: SectionHeaderFooterPatch; input?: DocumentStoryInputCommit }
  | { id: 'doc.command.set-section-setup'; sectionId: string; patch: DocumentSectionSetupPatch }
  | ({ id: 'docs.command.page-setup' } & DocumentPageSetupRequest)
  | ({ id: 'doc.command.refresh-header-footer-fields' } & Omit<DocumentStoryFieldRefreshRequest, 'stories' | 'bodySelection'>)
  | ({ id: 'doc.command.update-selected-fields' } & DocumentStoryFieldRefreshRequest)
  | ({ id: 'doc.command.insert-page-field'; sectionId: string } & DocumentPageField)
  | { id: 'doc.command.set-document-permission-rules'; rules: DocumentPermissionRule[] }
  | ({ id: 'doc.command.insert-table-of-contents' } & DocumentTocInsertionRequest)
  | { id: 'doc.command.update-table-of-contents'; tocId: string; mode: DocumentTocUpdateMode; pageNumbers?: DocumentTocPageNumbers; pageLocations?: DocumentTocPageLocations; timestamp?: number; preserveInputSelection?: boolean }
  | { id: 'doc.command.delete-table-of-contents'; tocId: string; timestamp?: number; preserveInputSelection?: boolean }
  | { id: 'doc.command.set-heading-collapsed'; paragraphId: string; collapsed: boolean }

/** Menus, Canvas, keyboard and API carry the same explicit auxiliary-content address. */
export type DocumentCommand = DocumentBodyCommand & {
  /** The editor resolves each member again in the same draft before editing. */
  listSelection?: DocumentListRangeRequest
  host?: DocumentAuxiliaryBlockHost
  /** Public model edits preserve the interactive caret; UI commands omit this. */
  preserveInputSelection?: boolean
  /** Explicit inside-control affinity, captured with the source selection. */
  activeContentControlId?: string
}

export function documentCommandSupportsListSelection(command: DocumentCommand): boolean {
  return !('story' in command && command.story) && !('tableScope' in command && command.tableScope)
    && ['doc.command.insert-text', 'doc.command.delete', 'doc.command.paste-blocks', 'doc.command.format-text',
      'doc.command.clear-formatting', 'doc.command.change-font-size', 'doc.command.format-paragraph',
      'doc.command.set-proofing-language', 'doc.command.change-text-case', 'doc.command.apply-format-painter',
      'doc.command.change-paragraph-indent', 'doc.command.toggle-paragraph-spacing', 'doc.command.set-paragraph-named-style',
      'doc.command.change-list-nesting-level', 'doc.command.set-list-nesting-level', 'doc.command.set-block-type'].includes(command.id)
}
export function documentCommandSupportsBlockHost(command: Pick<DocumentCommand, 'id'>): boolean {
  return !['doc.command.set-document-permission-rules', 'doc.command.set-section-header-footer', 'doc.command.set-section-setup', 'docs.command.page-setup', DOCUMENT_WATERMARK_COMMAND,
    'doc.command.set-font-asset', 'doc.command.remove-font-asset',
    'doc.command.insert-section-break', 'doc.command.insert-column-break', 'doc.command.insert-page-break',
    'doc.command.refresh-header-footer-fields', 'doc.command.insert-table-of-contents', 'doc.command.update-table-of-contents', 'doc.command.delete-table-of-contents',
    'doc.command.set-heading-collapsed', 'doc.command.add-bookmark', 'doc.command.update-bookmark', 'doc.command.remove-bookmark'].includes(command.id)
}

export function documentPageSetupCommandState(model: DocumentModel, context: DocumentPermissionContext) {
  return resolveDocumentPermission(model.permissionRules ?? [], context, 'edit')
}

function blockContainer(model: DocumentModel, point: TextTarget): DocumentBlock[] {
  const actual = findDocumentBlockContainer(model, point.cellBlockId ?? point.blockId)
  if (actual) return actual
  if (point.row == null) return model.blocks
  const block = findDocumentBlock(model, point.blockId)
  return block ? tableForBlock(block)?.rows[point.row]?.cells[point.col ?? 0]?.blocks ?? model.blocks : model.blocks
}

function findBlockById(blocks: readonly DocumentBlock[], id: string): DocumentBlock | undefined {
  for (const block of blocks) {
    if (block.id === id) return block
    for (const container of documentBlockChildContainers(block)) {
        const nested = findBlockById(container, id)
        if (nested) return nested
    }
  }
  return undefined
}

function adjacentChecklistId(model: DocumentModel, target: TextTarget | undefined): string | undefined {
  if (!target) return undefined
  const siblings = blockContainer(model, target), index = siblings.indexOf(blockAtPoint(model, target)!)
  if (index < 0) return undefined
  for (const block of [siblings[index - 1], siblings[index + 1]]) {
    if (block?.type === DocBlockType.Checklist && block.checklist?.listId) return block.checklist.listId
  }
  return undefined
}

function pointForBlock(template: DocumentPoint, block: DocumentBlock, offset: number): DocumentPoint {
  return template.row == null ? { blockId: block.id, offset } : { ...template, cellBlockId: block.id, offset }
}

export function documentTabCommand(model: DocumentModel, selection: DocumentSelection, shift: boolean): DocumentCommand | undefined {
  if (selection.tableSelection) return { id: 'doc.command.table-tab', direction: shift ? -1 : 1 }
  const targets = selectedTargets(model, selection), direction = shift ? -1 : 1
  const blocks = targets.map(target => blockAtPoint(model, target))
  const isList = (b?: DocumentBlock) => !!b && blockHasNumbering(b)
  if (blocks.length > 1 && blocks.some(isList)) return { id: 'doc.command.change-list-nesting-level', direction }
  const block = blocks[0], target = targets[0]
  if (block && target && isList(block) && orderedSelection(model, selection).start.offset === 0) {
    const container = blockContainer(model, target), index = container.indexOf(block)
    const id = blockNumberingId(block)
    const hasPrevious = id ? container.slice(0, index).some(b => blockNumberingId(b) === id) : container[index - 1]?.type === block.type
    if (hasPrevious) return { id: 'doc.command.change-list-nesting-level', direction }
  }
  if (selection.focus.row != null) return { id: 'doc.command.table-tab', direction }
}

function numberingStyleKey(block: DocumentBlock): string {
  return blockListPreset(block) ?? JSON.stringify(blockNumberingDefinition(block)?.abstract ?? { type: block.type })
}

function targetForBlock(model: DocumentModel, block: DocumentBlock): TextTarget | undefined {
  return textTargets(model).find(target => blockAtPoint(model, target) === block)
}

function replaceImportedNumberingMarkers(model: DocumentModel, targets: readonly TextTarget[], selection: DocumentSelection, context: DocumentPermissionContext): DocumentSelection {
  const plans = targets.flatMap(target => {
    const block = blockAtPoint(model, target)
    return block?.metadata.officeNumberingMarker ? [{ target, block, length: officeNumberingPrefixLength(block) ?? 0 }] : []
  })
  if (!plans.length) return selection
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', plans.flatMap(({ target, length }) => permissionTargetsForSelection(model, {
    anchor: { ...target, offset: 0 }, focus: { ...target, offset: length },
  })))
  const controlPlan: DocumentModel = { ...model, contentControls: model.contentControls && getDocumentContentControls(model) }
  for (const { target, length } of plans) {
    if (length) transformContentControlsForBlockEdit(controlPlan, target.cellBlockId ?? target.blockId, 0, length, 0)
  }
  model.contentControls = controlPlan.contentControls
  for (const { target, block, length } of plans) {
    if (length) {
      let remaining = length
      const bodyRuns: DocumentRun[] = []
      for (const run of runsForTarget(model, target)) {
        if (!run.text.length || remaining === 0) bodyRuns.push({ ...run })
        else if (remaining >= run.text.length) remaining -= run.text.length
        else { bodyRuns.push(...sliceRuns([run], remaining)); remaining = 0 }
      }
      // Cached labels may precede zero-length footnote/field objects. Keep
      // those identities when the label is explicitly replaced or cleared.
      transformDocumentTextFieldsForBlockEdit(block, 0, length, '', undefined, model)
      const sourceNoteReferences = documentNoteReferenceOffsets(block.runs)
      block.runs = bodyRuns.length ? bodyRuns : [createRun()]
      delete block.metadata.html
      if (target.row !== undefined) {
        const container = findDocumentBlock(model, target.blockId)
        if (container) delete container.metadata.html
      }
      transformDocumentCommentAnchorsForTextEdit(model, target.cellBlockId ?? target.blockId, 0, length, '', Date.now(), sourceNoteReferences)
    }
    delete block.metadata.officeNumberingMarker
  }
  const point = (current: DocumentPoint): DocumentPoint => {
    const plan = plans.find(plan => sameTarget(plan.target, current))
    return plan?.length ? { ...current, offset: Math.max(0, current.offset - plan.length) } : current
  }
  return { ...selection, anchor: point(selection.anchor), focus: point(selection.focus) }
}

function legacyNumberingTargets(model: DocumentModel, block: DocumentBlock): TextTarget[] {
  const target = targetForBlock(model, block)
  if (!target) return []
  const container = blockContainer(model, target), index = container.indexOf(block), key = numberingStyleKey(block)
  const compatible = (candidate: DocumentBlock | undefined) => candidate?.type === block.type && !blockNumberingId(candidate) && numberingStyleKey(candidate) === key
  let first = index, last = index
  while (compatible(container[first - 1])) first--
  while (compatible(container[last + 1])) last++
  const ids = new Set(container.slice(first, last + 1).map(candidate => candidate.id))
  return textTargets(model).filter(candidate => ids.has(candidate.cellBlockId ?? candidate.blockId))
}

export function orderedNumberingParagraph(block: DocumentBlock | undefined): block is DocumentBlock {
  if (!block || block.type === DocBlockType.Checklist || !blockHasNumbering(block)) return false
  const { level } = blockListLevel(block)
  if (level) return level.format !== 'bullet' && !level.pictureBullet && level.pictureBulletId === undefined
  const preset = blockListPreset(block)
  return block.type === DocBlockType.Numbered || !!preset && listKind(preset) === 'numbered'
}

function numberingCommandPlan(model: DocumentModel, selection: DocumentSelection): { block: DocumentBlock; targets: TextTarget[] } | undefined {
  const first = selectedTargets(model, selection)[0], block = first && blockAtPoint(model, first)
  if (!first || !orderedNumberingParagraph(block)) return
  const targets = textTargets(model), index = targets.findIndex(target => sameTarget(target, first)), id = blockNumberingId(block)
  if (index < 0) return
  if (!id) {
    const legacy = legacyNumberingTargets(model, block), start = legacy.findIndex(target => sameTarget(target, first))
    return start < 0 ? undefined : { block, targets: legacy.slice(start) }
  }
  const affected: TextTarget[] = [], level = blockNumberingLevelIndex(block)
  // A native consecutive series has one counter across all depths. Ordinary
  // lists stop at a parent or another list, but may span plain paragraphs.
  const consecutive = blockNumberingDefinition(block)?.abstract.consecutiveNumbering === true
  for (let position = index; position < targets.length; position++) {
    const target = targets[position]!, candidate = blockAtPoint(model, target)
    if (!candidate || !blockHasNumbering(candidate)) continue
    if (candidate.type === DocBlockType.Checklist || blockNumberingId(candidate) !== id) {
      if (consecutive) continue
      break
    }
    if (!consecutive && blockNumberingLevelIndex(candidate) < level) break
    affected.push(target)
  }
  return { block, targets: affected }
}

function precedingCompatibleNumbering(model: DocumentModel, block: DocumentBlock): DocumentBlock | undefined {
  const targets = textTargets(model), current = targets.findIndex(target => blockAtPoint(model, target) === block)
  const level = blockNumberingLevelIndex(block), key = numberingStyleKey(block)
  const native = blockNumberingDefinition(block), preset = blockListPreset(block)
  let nativeFallback: DocumentBlock | undefined
  for (let index = current - 1; index >= 0; index--) {
    const candidate = blockAtPoint(model, targets[index]!)
    if (!orderedNumberingParagraph(candidate)) continue
    if (blockNumberingLevelIndex(candidate) === level) {
      if (preset && blockListPreset(candidate) || numberingStyleKey(candidate) === key) return candidate
    }
    // Imported multilevel headings and continuous Office counters can share a
    // definition with a previous parent even when no sibling exists yet.
    if (!nativeFallback && native && (block.type === DocBlockType.Heading || native.abstract.consecutiveNumbering === true)
      && numberingStyleKey(candidate) === key) nativeFallback = candidate
  }
  return nativeFallback
}

function sameNumberingSequence(model: DocumentModel, previous: DocumentBlock, block: DocumentBlock): boolean {
  const id = blockNumberingId(block), previousId = blockNumberingId(previous)
  const definition = blockNumberingDefinition(block), previousDefinition = blockNumberingDefinition(previous)
  if (id && previousId && definition?.abstract.consecutiveNumbering === true && previousDefinition?.abstract.consecutiveNumbering === true) {
    return numberingStyleKey(previous) === numberingStyleKey(block)
      && consecutiveNumberingGroup(definition, id).id === consecutiveNumberingGroup(previousDefinition, previousId).id
  }
  if (id || previousId) return !!id && id === previousId
  return legacyNumberingTargets(model, previous).some(target => blockAtPoint(model, target) === block)
}

function assertParagraphTargetsEditable(model: DocumentModel, targets: TextTarget[], context: DocumentPermissionContext) {
  if (!targets.length || !model.permissionRules?.length) assertDocumentPermission(model.permissionRules ?? [], context, 'edit')
  for (const target of targets) assertParagraphFormatTarget(model, target, context)
}

function numberingPermissionsAllowed(model: DocumentModel, targets: TextTarget[], permissionContext?: DocumentPermissionContext): boolean {
  try {
    assertParagraphTargetsEditable(model, targets, permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' })
    return true
  } catch { return false }
}

export function canRestartDocumentNumbering(model: DocumentModel, selection: DocumentSelection, permissionContext?: DocumentPermissionContext): boolean {
  const plan = numberingCommandPlan(model, selection)
  if (!plan) return false
  const preset = blockListPreset(plan.block), source = blockNumberingDefinition(plan.block) ?? (preset ? presetNumberingDefinition(preset) : undefined)
  return !!source?.levels.some(level => level.ilvl === blockNumberingLevelIndex(plan.block)) && numberingPermissionsAllowed(model, plan.targets, permissionContext)
}

export function canContinueDocumentNumbering(model: DocumentModel, selection: DocumentSelection, permissionContext?: DocumentPermissionContext): boolean {
  const plan = numberingCommandPlan(model, selection), previous = plan && precedingCompatibleNumbering(model, plan.block)
  if (!plan || !previous || sameNumberingSequence(model, previous, plan.block)) return false
  const targets = blockNumberingId(previous) ? plan.targets : [...legacyNumberingTargets(model, previous), ...plan.targets]
  return numberingPermissionsAllowed(model, targets, permissionContext)
}

export function isDocumentListNestingLevel(value: unknown): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0 && value <= 8
}

// ONLYOFFICE sdkjs 9d213886, word/api.js asc_SetNumberingLvl checks paragraph locks
// before changing the level of each numbered paragraph under its existing NumId.
function listNestingTargets(model: DocumentModel, selection: DocumentSelection, context: DocumentPermissionContext) {
  return selectedTargets(model, selection).flatMap(target => {
    const block = blockAtPoint(model, target)
    if (!block || block.type === DocBlockType.Checklist || !blockHasNumbering(block)) return []
    const range = { anchor: { ...target, offset: 0 }, focus: { ...target, offset: runText(block.runs).length } }
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, range))
    assertDocumentTextSelectionEditable(model, range)
    const preset = blockListPreset(block)
    const definition = blockNumberingDefinition(block) ?? (preset ? presetNumberingDefinition(preset) : undefined)
    const { index, maximum, level } = blockListLevel(block)
    const kind: ListKind = level?.format !== 'none' && orderedNumberingParagraph(block) ? 'numbered' : 'bullet'
    return [{ target, block, definition, index, maximum, kind }]
  })
}

function supportsNestingLevel(paragraph: ReturnType<typeof listNestingTargets>[number], level: number): boolean {
  return level <= paragraph.maximum && (paragraph.definition?.levels.some(entry => entry.ilvl === level) ?? true)
}

function markerSelectionForCommand(model: DocumentModel, selection: DocumentSelection, id?: string): DocumentSelection {
  if (id === undefined) return selection
  const target = textTargets(model).find(item => (item.cellBlockId ?? item.blockId) === id)
  if (!target) throw new RangeError('列表标记目标已失效。')
  return { anchor: { ...target, offset: 0 }, focus: { ...target, offset: 0 } }
}

/** A list may span unrelated paragraphs. Never expand disjoint ranges to their hull. */
export function documentListSelectionRanges(model: DocumentModel, request: DocumentListRangeRequest, context: DocumentPermissionContext): DocumentSelection[] {
  const { markerBlockId, mode = 'item' } = request
  if (!markerBlockId || !['item', 'level', 'list'].includes(mode)) throw new RangeError('列表选区参数无效。')
  const target = textTargets(model).find(entry => (entry.cellBlockId ?? entry.blockId) === markerBlockId)
  if (!target) throw new RangeError('列表标记目标已失效。')
  const point = { ...target, offset: 0 }
  const { paragraphs } = markerParagraphs(model, { anchor: point, focus: point }, mode)
  const ranges = paragraphs.map(({ target, block }) => ({ anchor: { ...target, offset: 0 }, focus: { ...target, offset: runText(block.runs).length } }))
  assertDocumentPermission(model.permissionRules ?? [], context, 'view', ranges.flatMap(range => permissionTargetsForSelection(model, range)))
  return ranges
}

export interface DocumentListMarkerSelection {
  blockId: string
  mode: DocumentListMarkerMode
  level: number
  members: ReadonlyMap<string, ListKind>
  listIds: ReadonlySet<string>
}

/** Marker interaction is independent from the text range and never changes its offsets. */
export function selectDocumentListMarker(model: DocumentModel, point: DocumentPoint, gesture: 'click' | 'context' | DocumentListMarkerMode,
  previous?: DocumentListMarkerSelection): DocumentListMarkerSelection {
  const selection = { anchor: point, focus: point }, blockId = point.cellBlockId ?? point.blockId
  const { index, paragraphs } = markerParagraphs(model, selection, 'list')
  const sameList = previous?.listIds.has(blockId), sameLevel = sameList && previous?.level === index
  const mode = gesture === 'click' ? sameLevel ? 'item' : 'level'
    : gesture === 'context' ? previous && (sameLevel || sameList && previous.mode === 'list') ? previous.mode : 'level' : gesture
  const members = new Map<string, ListKind>(), listIds = new Set<string>()
  for (const item of paragraphs) {
    listIds.add(item.block.id)
    if (mode === 'level' && item.index !== index || mode === 'item' && item.block.id !== blockId) continue
    members.set(item.block.id, orderedNumberingParagraph(item.block) ? 'numbered' : 'bullet')
  }
  if (!members.has(blockId)) throw new RangeError('列表标记不在当前内容区。')
  return { mode, blockId, level: index, members, listIds }
}

function markerParagraphs(model: DocumentModel, selection: DocumentSelection, mode: DocumentListMarkerMode) {
  const first = selectedTargets(model, selection)[0], active = first && blockAtPoint(model, first)
  if (!first || !active || !blockHasNumbering(active) || active.type === DocBlockType.Checklist || !blockListLevel(active).level) throw new RangeError('请先选择列表项。')
  const id = blockNumberingId(active), index = blockListLevel(active).index
  const candidates = mode === 'item' ? [first] : id ? textTargets(model) : legacyNumberingTargets(model, active)
  const paragraphs = candidates.flatMap(target => {
    const block = blockAtPoint(model, target)
    if (!block || block.type === DocBlockType.Checklist || id && blockNumberingId(block) !== id) return []
    const current = blockListLevel(block)
    if (mode === 'level' && current.index !== index) return []
    if (!current.level) throw new RangeError('列表级别缺少定义。')
    return [{ target, block, index: current.index }]
  })
  return { active, index, paragraphs }
}

function editListMarkers(model: DocumentModel, selection: DocumentSelection, input: DocumentListMarkerCommand, context: DocumentPermissionContext) {
  const command = documentListMarkerCommand(input.id, input)
  if (!command) throw new RangeError('列表标记参数无效。')
  const { active, index, paragraphs } = markerParagraphs(model, markerSelectionForCommand(model, selection, command.markerBlockId), command.mode ?? 'list')
  const targets = paragraphs.map(item => item.target)
  assertParagraphTargetsEditable(model, targets, context)
  if (command.id === 'docs-list.command.promote' || command.id === 'docs-list.command.demote') {
    const delta = command.id === 'docs-list.command.promote' ? -1 : 1
    const changes = paragraphs.flatMap(item => {
      const level = adjacentListLevel(item.block, delta)
      return level === undefined ? [] : [{ ...item, level }]
    })
    const next = replaceImportedNumberingMarkers(model, changes.map(item => item.target), selection, context)
    for (const { block, level } of changes) applyListNestingLevel(block, level)
    return next
  }
  if (command.id === 'docs-list.command.set-prefix-suffix' && !orderedNumberingParagraph(active)) throw new RangeError('前后缀只适用于编号列表。')
  const levels = new Set(command.id === 'docs-list.command.set-prefix-suffix' && command.mode === 'list' ? paragraphs.map(item => item.index) : [index])
  const updates = paragraphs.map(({ block }) => ({ block, definition: documentListMarkerDefinition(block, command, levels) }))
  const next = replaceImportedNumberingMarkers(model, targets, selection, context)
  for (const { block, definition } of updates) block.metadata.numberingDefinition = definition
  return next
}

export interface DocumentListNestingMenuState {
  markerModes?: DocumentListMarkerMode[]
  kind: ListKind
  level?: number
  options: Array<{ value: number; preview?: string; disabled: boolean }>
}

export function documentListNestingMenuState(model: DocumentModel, selection: DocumentSelection,
  context: DocumentPermissionContext): DocumentListNestingMenuState | undefined {
  let targets: ReturnType<typeof listNestingTargets>
  try { targets = listNestingTargets(model, selection, context) } catch { return undefined }
  const first = targets[0]
  if (!first || targets.some(paragraph => paragraph.kind !== first.kind)) return undefined
  const levels = first.definition?.levels
  const markerModes = (['item', 'level', 'list'] as const).filter(mode => {
    try {
      const { paragraphs } = markerParagraphs(model, selection, mode)
      return paragraphs.length > 0 && numberingPermissionsAllowed(model, paragraphs.map(item => item.target), context)
    } catch { return false }
  })
  return { markerModes, kind: first.kind, level: targets.every(paragraph => paragraph.index === first.index) ? first.index : undefined,
    options: Array.from({ length: 9 }, (_, value) => ({ value,
      preview: levels?.find(level => level.ilvl === value)?.text?.replace(/%([1-9])/g, (_, slot: string) => {
        const source = levels?.find(level => level.ilvl === Number(slot) - 1)
        return formatListOrdinal(source?.start ?? 1, source?.format ?? 'decimal', source?.minimumDigits, source?.customFormat)
      }),
      disabled: targets.some(paragraph => !supportsNestingLevel(paragraph, value)),
    })),
  }
}

// Paragraph-wide edits must check the whole block, not just the caret or selected prefix.
function assertParagraphFormatTarget(model: DocumentModel, target: TextTarget, context: DocumentPermissionContext) {
  const block = blockAtPoint(model, target)
  if (!block || !['paragraph', 'heading', 'quote', 'bullet', 'numbered', 'checklist'].includes(block.type)) throw new TypeError('Paragraph formatting requires a text paragraph')
  if (!model.permissionRules?.length && !model.contentControls?.length) return
  const range = { anchor: { ...target, offset: 0 }, focus: { ...target, offset: runText(block.runs).length } }
  if (model.permissionRules?.length) assertDocumentPermission(model.permissionRules, context, 'edit', permissionTargetsForSelection(model, range))
  if (model.contentControls?.length) assertDocumentTextSelectionEditable(model, range)
}

export function canFormatDocumentParagraphs(model: DocumentModel, selection: DocumentSelection, context: DocumentPermissionContext, tableScope?: 'top-left'): boolean {
  try {
    const targets = paragraphCommandTargets(model, selection, tableScope)
    if (!tableScope) assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, selection))
    for (const target of targets) assertParagraphFormatTarget(model, target, context)
    return targets.length > 0
  } catch { return false }
}

// Imported numbering definitions need not contain all nine levels.
function adjacentListLevel(block: DocumentBlock, direction: -1 | 1): number | undefined {
  const { index, maximum } = blockListLevel(block)
  const levels = blockNumberingDefinition(block)?.levels
  for (let next = index + direction; next >= 0 && next <= maximum && next <= 8; next += direction) {
    if (!levels || levels.some(entry => entry.ilvl === next)) return next
  }
}

type ParagraphIndentChange = { target: TextTarget; block: DocumentBlock; level?: number; left?: number }
function paragraphIndentPlan(model: DocumentModel, selection: DocumentSelection, direction: -1 | 1): ParagraphIndentChange[] {
  if (direction !== -1 && direction !== 1) throw new RangeError('Paragraph indentation direction must be -1 or 1')
  return selectedTargets(model, selection).flatMap<ParagraphIndentChange>(target => {
    const block = blockAtPoint(model, target)
    if (!block || !['paragraph', 'heading', 'quote', 'bullet', 'numbered', 'checklist'].includes(block.type)) return []
    if (blockHasNumbering(block)) {
      const level = adjacentListLevel(block, direction)
      return level === undefined ? [] : [{ target, block, level }]
    }
    const current = block.style.indentStart ?? block.style.indent * 24
    const left = documentNextParagraphIndent(block.style, direction)
    return left === current ? [] : [{ target, block, left }]
  })
}

function prepareDocumentParagraphIndent(model: DocumentModel, selection: DocumentSelection, direction: -1 | 1, context: DocumentPermissionContext) {
  const changes = paragraphIndentPlan(model, selection, direction)
  assertParagraphTargetsEditable(model, changes.map(change => change.target), context)
  return changes
}

export function canChangeDocumentParagraphIndent(model: DocumentModel, selection: DocumentSelection, direction: -1 | 1, permissionContext?: DocumentPermissionContext): boolean {
  try {
    return prepareDocumentParagraphIndent(model, selection, direction, permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' }).length > 0
  } catch { return false }
}

function paragraphCommandTargets(model: DocumentModel, selection: DocumentSelection, tableScope?: 'top-left'): TextTarget[] {
  if (tableScope === undefined) return selectedTargets(model, selection)
  if (tableScope !== 'top-left' || !selection.tableSelection) throw new RangeError('请选择表格范围。')
  return documentTableSelectedTextTargets(model, selection.tableSelection, tableScope)
}

function namedParagraphStyleTargets(model: DocumentModel, selection: DocumentSelection, context: DocumentPermissionContext, tableScope?: 'top-left') {
  return paragraphCommandTargets(model, selection, tableScope).flatMap((target) => {
    const block = blockAtPoint(model, target)
    if (!block || !['paragraph', 'heading', 'quote', 'bullet', 'numbered', 'checklist'].includes(block.type)) return []
    const range = { anchor: { ...target, offset: 0 }, focus: { ...target, offset: runText(block.runs).length } }
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, range))
    assertDocumentTextSelectionEditable(model, range)
    return [block]
  })
}

export function documentNamedParagraphStyleState(model: DocumentModel, selection: DocumentSelection, permissionContext?: DocumentPermissionContext,
  tableScope?: 'top-left'): { available: boolean; reason?: string } {
  try {
    const targets = namedParagraphStyleTargets(model, selection, permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' }, tableScope)
    return targets.length ? { available: true } : { available: false, reason: '当前选择没有可设置段落样式的文字。' }
  } catch (error) {
    return { available: false, reason: error instanceof Error ? error.message : String(error) }
  }
}

/** Model mutation only. The application command bus owns the resulting history snapshot. */
export function executeDocumentCommand(
  model: DocumentModel,
  selection: DocumentSelection,
  command: DocumentCommand,
  permissionContext?: DocumentPermissionContext,
  sourceModel: DocumentModel = model,
): DocumentSelection {
  if (command.listSelection !== undefined) throw new RangeError('列表多范围命令需要编辑器事务。')
  if (isDocumentFontCommand(command)) {
    if (command.host) throw new RangeError('字体资源作用于完整文档。')
    return executeDocumentFontCommand(model, selection, command, permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' })
  }
  if (isDocumentBookmarkCommand(command)) {
    if (command.host) throw new RangeError('书签命令使用 rangeHost 指定目标内容区。')
    return executeDocumentBookmarkCommand(model, selection, command, permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' })
  }
  if (command.id === DOCUMENT_WATERMARK_COMMAND) {
    if (command.host) throw new RangeError('作者水印作用于完整文档。')
    setDocumentWatermarks(model, command.watermark, permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' })
    return selection
  }
  const expandsHeading = documentHeadingExpansionForEdit(model, selection, command)
  if (expandsHeading) {
    const context = permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' }
    const candidate = cloneModel(model)
    const expandedSelection = setDocumentHeadingCollapsed(candidate, selection, expandsHeading, false, context)
    const next = command.id === 'doc.command.insert-text'
      ? executeDocumentCommand(candidate, expandedSelection, command, context, sourceModel) : expandedSelection
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
    Object.assign(model, candidate)
    return next
  }
  if (command.id === 'docs.command.page-setup') {
    if (command.host) throw new RangeError('页面设置作用于完整文档。')
    const context = permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' }
    const permission = documentPageSetupCommandState(model, context)
    if (!permission.allowed) throw new Error('没有编辑此文档的权限。')
    const candidate = prepareDocumentPageSetup(model, command)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
    Object.assign(model, candidate)
    return selection
  }
  if (command.id === 'doc.command.insert-horizontal-line-bellow') {
    if (command.afterBlockId !== undefined) return executeDocumentCommand(model, selection,
      { ...command, id: 'doc.command.horizontal-line' }, permissionContext, sourceModel)
    if (selection.tableSelection) throw new RangeError('分隔线需要文字插入位置。')
    const scoped = command.host ? documentModelForBlockHost(model, command.host) : model
    const point = clampPoint(scoped, selection.focus)
    return executeDocumentCommand(model, collapsedSelection({ ...point, offset: runText(runsForTarget(scoped, point)).length }),
      { ...command, id: 'doc.command.horizontal-line' }, permissionContext, sourceModel)
  }
  const blockControls = (model.contentControls ?? []).some(control => control.blockRange)
  const pictureControls = (model.contentControls ?? []).some(control => control.type === DocControlType.Picture && typeof control.metadata?.pictureBlockId === 'string')
  const sectionWatermarks = !command.host && model.watermark?.rules.some(rule => rule.scope.kind === 'section')
  const pastedDrawingOwners = (blocks: readonly DocumentBlock[]): boolean => blocks.some(block =>
    block.metadata.documentClipboardDrawings !== undefined || block.runs.some(run => documentShapeAtom(run) || documentChartAtom(run))
    || documentBlockChildContainers(block).some(pastedDrawingOwners))
  const shapeOwners = !!model.shapes?.length || !!model.charts?.length
    || command.id === 'doc.command.paste-blocks' && pastedDrawingOwners(command.blocks)
  const bookmarkOwners = documentBookmarkMetadata(model.metadata).length > 0
  const embeddedOwners = hasDocumentEmbeddedBlocks(model)
    || command.id === 'doc.command.paste-blocks' && hasDocumentEmbeddedBlocks({ ...model, blocks: command.blocks })
  if (!blockControls && !pictureControls && !sectionWatermarks && !shapeOwners && !bookmarkOwners && !embeddedOwners && !hasManagedDocumentQuotePagination(model)) return executeDocumentCommandMutation(model, selection, command, permissionContext, sourceModel)
  const candidate = cloneModel(model)
  const result = executeDocumentCommandMutation(candidate, selection, command, permissionContext, sourceModel)
  if (sectionWatermarks) reconcileDocumentWatermarkSections(model, candidate)
  if (pictureControls) synchronizeDocumentPictureControlImages(model, candidate)
  if (shapeOwners) reconcileDocumentShapesAfterTextEdit(model, candidate)
  if(model.charts?.length||candidate.charts?.length)reconcileDocumentChartsAfterTextEdit(model,candidate)
  if (bookmarkOwners) reconcileDocumentBookmarkStructures(model, candidate)
  if (candidate.watermark) reconcileDocumentWatermarkPlacementSources(candidate)
  if (embeddedOwners) reconcileDocumentEmbeddedEdits(model, candidate)
  reconcileDocumentQuotePagination(candidate)
  assertDocumentParagraphPaginationChangesEditable(model, candidate)
  if (blockControls) reconcileDocumentContentControlBlockEdits(model, candidate, { selection, activeControlId: command.activeContentControlId,
    absorbAdjacentInsertions: !('afterBlockId' in command && command.afterBlockId !== undefined) && ['doc.command.insert-text', 'doc.command.paste-blocks', 'doc.command.insert-table-of-contents', 'doc.command.insert-image',
      'doc.command.insert-latex-formula', 'doc.command.insert-embedded-unit',
      'doc.command.insert-table', 'doc.command.create-table', 'doc.command.insert-divider', 'doc.command.horizontal-line', 'doc.command.insert-horizontal-line-bellow', 'doc.command.insert-page-break', 'doc.command.insert-column-break',
      'doc.command.insert-section-break'].includes(command.id) })
  validateDocumentContentControlRanges(candidate)
  const context = permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' }
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', [...permissionTargetsForChangedBlocks(model, candidate), ...documentShapeMutationPermissionTargets(model, candidate)])
  Object.assign(model, candidate)
  return result
}

function executeDocumentCommandMutation(
  model: DocumentModel,
  selection: DocumentSelection,
  command: Exclude<DocumentCommand, { id: 'doc.command.insert-horizontal-line-bellow' }>,
  permissionContext?: DocumentPermissionContext,
  sourceModel: DocumentModel = model,
): DocumentSelection {
  const context = permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' }
  if (command.id === 'doc.command.indent-code-block') return executeDocumentStructureCommand(model, selection, command, context)
  if (command.id === 'doc.command.update-code-block') {
    const scoped = command.host ? documentModelForBlockHost(model, command.host) : model
    const block = findDocumentBlock(scoped, command.blockId)
    if (block && block.type !== DocBlockType.Code && codeBlockData(block)) {
      return updateCodeBlockWithSelection(model, command.blockId, { ...(command.source === undefined ? {} : { source: command.source }),
        ...(command.patch?.language === undefined ? {} : { language: command.patch.language }),
        ...(command.patch?.showLineNumbers === undefined ? {} : { lineNumbers: command.patch.showLineNumbers }),
        ...(command.patch?.tabSize === undefined ? {} : { tabSize: command.patch.tabSize }),
        ...(command.patch?.wrap === undefined ? {} : { wrap: command.patch.wrap }),
        ...(command.fontFamily === undefined ? {} : { fontFamily: command.fontFamily }) }, selection, context).selection ?? selection
    }
    return executeDocumentStructureCommand(model, selection, command, context)
  }
  if (command.host) {
    const host = command.host
    if (!documentCommandSupportsBlockHost(command)
      || ((command.id === 'doc.command.format-text' || command.id === 'doc.command.change-font-size' || command.id === 'doc.command.clear-formatting') && command.story)) throw new RangeError('该命令需要使用对应的内容区或节级 API。')
    const draft = cloneModel(model)
    inheritDocumentRevisionTracking(model, draft)
    const scoped = documentModelForBlockHost(draft, host, true)
    const local: DocumentCommand = { ...command }
    delete local.host
    let next: DocumentSelection
    if (local.id === 'doc.command.insert-page-field') {
      if (host.kind !== DocHostKind.Story || local.sectionId !== host.sectionId || local.story !== host.story || selection.tableSelection || !sameTarget(selection.anchor, selection.focus)) throw new RangeError('页面字段需要位于当前页眉页脚的同一段落内。')
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(scoped, selection))
      const cache = local.cachedResult ?? ''
      next = replaceSelectionText(scoped, selection, cache, local.textStyle)
      const block = blockAtPoint(scoped, next.focus)!
      insertDocumentTextFields(block, [{ id: documentId('story-field'), field: local.field, instruction: local.instruction, cachedResult: cache,
        startOffset: 0, endOffset: cache.length, locked: local.locked, containsNestedFields: local.containsNestedFields,
        ...(local.metadata ? { metadata: cloneModel(local.metadata) } : {}) }], next.focus.offset - cache.length)
    } else {
      if (local.id === 'doc.command.update-selected-fields') { local.stories = []; local.bodySelection = cloneDocumentSelectionForHost(selection) }
      next = executeDocumentCommand(scoped, selection, local, context, sourceModel)
    }
    applyDocumentBlockHostModel(draft, host, scoped)
    reconcileDocumentWatermarkPlacementSources(draft)
    if (host.kind === DocHostKind.Story) assertDocumentStoryLocksPreserved(resolveSectionHeaderFooter(model, host.sectionId), resolveSectionHeaderFooter(draft, host.sectionId), host.story, model)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, draft))
    Object.assign(model, draft)
    transferDocumentRevisionTextEdits(draft, model)
    return next
  }
  if (command.id === 'doc.command.set-document-permission-rules') {
    if (!canManageDocumentPermissions(context)) throw new Error('Only the document permission administrator can update permission rules')
  } else if (command.id !== 'doc.command.set-paragraph-named-style' && command.id !== 'doc.command.change-paragraph-indent' && command.id !== 'doc.command.refresh-header-footer-fields' && command.id !== 'doc.command.update-selected-fields'
    && command.id !== 'doc.command.delete-public-range' && command.id !== 'doc.command.replace-public-range' && command.id !== 'doc.command.insert-paragraph' && command.id !== 'doc.command.remove-paragraph' && command.id !== 'doc.command.insert-public-rule'
    && command.id !== 'doc.command.insert-table' && command.id !== 'doc.command.create-table' && command.id !== 'doc.command.table-tab' && !isDocumentTableCommand(command) && !isDocumentStructureCommand(command) && !isDocumentLatexCommand(command) && !isDocumentImageCommand(command) && !isDocumentShapeCommand(command) && !isDocumentChartCommand(command) && !isDocumentDrawingCommand(command) && !isDocumentHyperlinkCommand(command)
    && !(selection.tableSelection && command.id === 'doc.command.paste-blocks') && !(command.id === 'doc.command.set-block-type' && command.tableScope === 'top-left')
    && !((command.id === 'doc.command.clear-formatting' || command.id === 'doc.command.format-text' || command.id === 'doc.command.change-font-size') && command.story)) {
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', 'sectionId' in command ? [
      { scope: 'section', id: command.sectionId }, { scope: 'section', id: getDocumentSectionPermissionObjectId('', documentPublicSectionId(model, command.sectionId)) },
    ] : permissionTargetsForSelection(model, selection))
  }
  if (isDocumentTableCommand(command)) return executeDocumentTableCommand(model, selection, command, context)
  if (isDocumentImageCommand(command)) return executeDocumentImageCommand(model, selection, command, context, replaceSelectionText)
  if (isDocumentShapeCommand(command)) return executeDocumentShapeCommand(model, selection, command, context, replaceSelectionText)
  if(isDocumentChartCommand(command))return executeDocumentChartCommand(model,selection,command,context,replaceSelectionText)
  if(isDocumentDrawingCommand(command))return executeDocumentDrawingCommand(model,selection,command,context,replaceSelectionText)
  if (isDocumentHyperlinkCommand(command)) return executeDocumentHyperlinkCommand(model, selection, command, context,
    (candidate, target, text) => replaceSelectionText(candidate, target, text, undefined, { activeControlId: command.activeContentControlId }), sourceModel)
  if (command.id === 'doc.command.exit-structured-block') {
    const block = findDocumentBlock(model, command.blockId)
    if (block && !isDocumentStructuredBlock(block) && codeBlockData(block)) {
      const paragraph = exitCodeBlock(model, block.id), target = paragraph && textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === paragraph.id)
      if (!target) throw new RangeError('代码块退出位置不存在。')
      return collapsedSelection({ ...target, offset: 0 })
    }
  }
  if (!command.activeContentControlId && (command.id === 'doc.command.delete' || command.id === 'doc.command.insert-text' && command.autoFormat === 'enter' && command.text === '\n')) {
    const boundary = documentDecoratedBoundaryCommand(model, selection, command.id === 'doc.command.insert-text' ? 'enter' : command.direction < 0 ? 'backward' : 'forward')
    if (boundary) return executeDocumentStructureCommand(model, selection, boundary, context)
  }
  if (isDocumentStructureCommand(command)) return executeDocumentStructureCommand(model, selection, command, context)
  if (isDocumentLatexCommand(command)) return executeDocumentLatexCommand(model, selection, command, context,
    (candidate, target, text) => replaceSelectionText(candidate, target, text, undefined, { activeControlId: command.activeContentControlId }))
  if (selection.tableSelection && (command.id === 'doc.command.insert-text' || command.id === 'doc.command.delete')) {
    const view = selection.tableSelection
    return executeDocumentTableCommand(model, selection, { id: 'doc.command.table-set-range-text', tableId: view.tableId, range: view.range,
      mode: command.id === 'doc.command.delete' || !command.text ? 'clear' : 'replace',
      ...(command.id === 'doc.command.insert-text' ? { text: command.text, marks: command.marks } : {}) }, context)
  }
  if (selection.tableSelection && command.id === 'doc.command.paste-blocks') {
    const plan = prepareDocumentTablePasteMutation(model, selection, command.blocks, context, command.tablePasteMode)
    if (plan.changed) Object.assign(model, plan.model)
    return plan.selection
  }
  switch (command.id) {
    case 'doc.command.change-text-case': return changeDocumentTextCase(model, selection, command, context, command.activeContentControlId)
    case 'doc.command.insert-paragraph': return insertDocumentIndependentParagraph(model, command, command.text, context)
    case 'doc.command.remove-paragraph': return removeDocumentIndependentParagraph(model, command.paragraphId, command.preserveTerminator, context)
    case 'doc.command.delete-public-range': return deleteDocumentPublicRangePlan(model, command.plan, selection, context)
    case 'doc.command.insert-public-rule': return insertDocumentPublicHorizontalRule(model, command, context)
    case 'doc.command.replace-public-range': return replaceDocumentPublicText(model, selection, command, context)
    case 'doc.command.set-heading-collapsed': return setDocumentHeadingCollapsed(model, selection, command.paragraphId, command.collapsed, context)
    case 'doc.command.insert-text': {
      const controlEdit = { activeControlId: command.activeContentControlId }
      return applyDocumentInputAutoFormat(model, selection, command.text, command.autoFormat, context, controlEdit, command.marks)
        ?? replaceSelectionText(model, selection, command.text, command.marks, controlEdit)
    }
    case 'doc.command.delete': return deleteContent(model, selection, command.direction, context, { activeControlId: command.activeContentControlId }, command.granularity)
    case 'doc.command.format-text': {
      const patch = documentRunFormatPatch(command.patch, command.clearFields)
      if (command.story) applyDocumentStoryTextFormatting(model, command.story, patch, context)
      else formatText(model, selection, selectionFontPatch(model, selection, patch))
      return selection
    }
    case 'doc.command.set-proofing-language': {
      const proofing = validatedDocumentProofingLanguage(command.proofing)
      if (selectionCollapsed(selection)) throw new RangeError('请先选择需要修改校对语言的文字。')
      assertDocumentTextSelectionEditable(model, selection)
      formatText(model, selection, run => run.text === '\uFFFC' || run.metadata?.noteReference || run.metadata?.noteBodyMarker
        ? {} : { metadata: documentRunProofingMetadata(run, proofing) })
      return selection
    }
    case 'doc.command.change-font-size': {
      assertDocumentFontSizeDirection(command.direction)
      if (command.story) applyDocumentStoryFontSizeChange(model, command.story, command.direction, context)
      else {
        assertDocumentTextSelectionEditable(model, selection)
        const range = documentFontSizeSelection(model, selection)
        assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, range))
        formatText(model, range, run => documentFontSizePatch(run.fontSize, command.direction))
      }
      return selection
    }
    case 'doc.command.clear-formatting': {
      if (command.story) { applyDocumentStoryClearFormatting(model, command.story, context); return selection }
      const plan = prepareDocumentClearFormatting(model, selection, context)
      if (!plan) return selection
      const range = replaceImportedNumberingMarkers(model, plan.targets, plan.range, context)
      applyDocumentClearFormatting(model, range, plan.targets, plan.defaults)
      return range
    }
    case 'doc.command.apply-format-painter': {
      let range = documentPainterTarget(model, selection)
      if (!range) return selection
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, range))
      if (command.format.paragraph) range = replaceImportedNumberingMarkers(model, selectedTargets(model, range), range, context)
      formatText(model, range, command.format.text)
      const paragraph = command.format.paragraph
      if (paragraph) for (const target of selectedTargets(model, range)) {
        const block = blockAtPoint(model, target)
        if (block) applyPainterParagraph(block, paragraph)
      }
      return range
    }
    case 'doc.command.toggle-paragraph-spacing':
    case 'doc.command.format-paragraph': {
      const targets = selectedTargets(model, selection)
      let patch: DocumentParagraphStylePatch
      if (command.id === 'doc.command.toggle-paragraph-spacing') {
        assertDocumentParagraphSpacingPosition(command.position)
        const first = targets[0] && blockAtPoint(model, targets[0])
        if (!first) return selection
        patch = documentToggleParagraphSpacingPatch(model, first, command.position)
      } else patch = command.patch
      const updates = targets.flatMap((target) => {
        const block = blockAtPoint(model, target)
        if (!block) return []
        assertParagraphFormatTarget(model, target, context)
        const prepared = { ...block, style: { ...block.style }, metadata: cloneModel(block.metadata) }
        applyDocumentParagraphStylePatch(prepared, patch, command.id === 'doc.command.toggle-paragraph-spacing')
        return [{ block, style: prepared.style, metadata: prepared.metadata }]
      })
      for (const update of updates) { update.block.style = update.style; update.block.metadata = update.metadata }
      return selection
    }
    case 'doc.command.change-paragraph-indent': {
      const changes = prepareDocumentParagraphIndent(model, selection, command.direction, context)
      selection = replaceImportedNumberingMarkers(model, changes.filter(change => change.level !== undefined).map(change => change.target), selection, context)
      for (const change of changes) {
        if (change.level !== undefined) applyListNestingLevel(change.block, change.level)
        else if (change.left !== undefined) applyDocumentParagraphStylePatch(change.block, { indentStart: change.left })
      }
      return selection
    }
    case 'doc.command.set-paragraph-named-style': {
      const targets = namedParagraphStyleTargets(model, selection, context, command.tableScope)
      for (const block of targets) applyNamedParagraphStyle(block, command.namedStyle)
      return selection
    }
    case 'doc.command.toggle-checklist-item': {
      const block = findBlockById(model.blocks, command.blockId)
      if (!block || block.type !== DocBlockType.Checklist) throw new RangeError('The selected block is not a checklist item.')
      if (command.checked !== undefined && typeof command.checked !== 'boolean') throw new TypeError('Checklist checked must be a boolean')
      if (command.checked !== undefined && command.checked === (block.checklist?.checked === true)) return selection
      const target = targetForBlock(model, block)
      if (target) {
        const paragraphSelection = { anchor: { ...target, offset: 0 }, focus: { ...target, offset: runText(block.runs).length } }
        assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, paragraphSelection))
        assertDocumentTextSelectionEditable(model, paragraphSelection)
        selection = replaceImportedNumberingMarkers(model, [target], selection, context)
      }
      block.checklist = { listId: block.checklist?.listId || documentId('checklist'), checked: command.checked ?? block.checklist?.checked !== true }
      updateDocumentTaskParagraphSource(block)
      return selection
    }
    case 'doc.command.change-list-nesting-level': {
      if (command.direction !== -1 && command.direction !== 1) throw new RangeError('List nesting direction must be -1 or 1')
      const changes = selectedTargets(model, selection).flatMap(target => {
        const block = blockAtPoint(model, target)
        if (!block || !blockHasNumbering(block)) return []
        const level = adjacentListLevel(block, command.direction)
        if (level === undefined) return []
        assertParagraphFormatTarget(model, target, context)
        return [{ target, block, level }]
      })
      selection = replaceImportedNumberingMarkers(model, changes.map(change => change.target), selection, context)
      for (const change of changes) applyListNestingLevel(change.block, change.level)
      return selection
    }
    case 'doc.command.set-list-nesting-level': {
      if (!isDocumentListNestingLevel(command.level)) throw new RangeError('List nesting level must be an integer from 0 to 8')
      const targets = listNestingTargets(model, selection, context)
      if (targets.some(paragraph => !supportsNestingLevel(paragraph, command.level))) throw new RangeError('The numbering definition does not contain this level')
      const changes = targets.filter(paragraph => paragraph.index !== command.level)
      selection = replaceImportedNumberingMarkers(model, changes.map(change => change.target), selection, context)
      for (const { block } of changes) applyListNestingLevel(block, command.level)
      return selection
    }
    case 'docs-list.command.promote':
    case 'docs-list.command.demote':
    case 'docs-list.command.set-glyph-type':
    case 'docs-list.command.set-glyph-symbol':
    case 'docs-list.command.set-prefix-suffix':
      return editListMarkers(model, selection, command, context)
    case 'docs-list.command.set-start-number': {
      const request = documentListStartCommand(command)
      if (!request) throw new RangeError('起始编号参数无效。')
      return executeDocumentCommandMutation(model, selection, request.restartFromPrevious
        ? { id: 'doc.command.continue-list-numbering', markerBlockId: request.markerBlockId, host: command.host }
        : { id: 'doc.command.restart-list-numbering', start: request.startNumber, markerBlockId: request.markerBlockId, host: command.host }, permissionContext, sourceModel)
    }
    case 'doc.command.restart-list-numbering':
    case 'doc.command.continue-list-numbering': {
      const plan = numberingCommandPlan(model, markerSelectionForCommand(model, selection, command.markerBlockId))
      if (!plan) throw new RangeError('Numbering changes require a numbered paragraph')
      if (command.id === 'doc.command.continue-list-numbering') {
        const previous = precedingCompatibleNumbering(model, plan.block)
        if (!previous) throw new RangeError('No compatible preceding numbering instance is available')
        if (sameNumberingSequence(model, previous, plan.block)) return selection
        const previousTargets = blockNumberingId(previous) ? [] : legacyNumberingTargets(model, previous)
        const changedTargets = [...previousTargets, ...plan.targets]
        assertParagraphTargetsEditable(model, changedTargets, context)
        selection = replaceImportedNumberingMarkers(model, changedTargets, selection, context)
        if (!blockNumberingId(previous)) {
          const preset = blockListPreset(previous)
          const id = documentId('list')
          for (const target of previousTargets) {
            const block = blockAtPoint(model, target)
            if (!block) continue
            if (preset) block.list = { id, preset }
            else block.metadata.numberingListId = id
          }
        }
        for (const target of plan.targets) {
          const block = blockAtPoint(model, target)
          if (block) {
            const level = blockNumberingLevelIndex(block)
            copyBlockNumbering(previous, block)
            if (!['numbered', 'bullet', 'checklist'].includes(block.type)) block.metadata.numberingLevel = level
          }
        }
      } else {
        const start = command.start ?? 1
        if (!Number.isSafeInteger(start) || start < 0 || start > 2_147_483_647) throw new RangeError('The numbering start must be an integer between 0 and 2147483647')
        const preset = blockListPreset(plan.block)
        const source = blockNumberingDefinition(plan.block) ?? (preset ? presetNumberingDefinition(preset) : undefined)
        const level = blockNumberingLevelIndex(plan.block)
        if (!source?.levels.some(candidate => candidate.ilvl === level)) throw new RangeError('The imported numbering definition has no editable level for this paragraph')
        assertParagraphTargetsEditable(model, plan.targets, context)
        selection = replaceImportedNumberingMarkers(model, plan.targets, selection, context)
        const id = documentId('list')
        const instance: Record<string, unknown> = { ...source.instance, levelStartOverrides: { ...numberingRecord(source.instance.levelStartOverrides), [String(level)]: start } }
        if (source.abstract.consecutiveNumbering === true) instance.consecutiveListId = id
        const definition = numberingDefinitionFromParts(source.abstract, instance)
        for (const target of plan.targets) {
          const block = blockAtPoint(model, target)
          if (!block) continue
          const targetLevel = blockNumberingLevelIndex(block)
          clearBlockNumbering(block)
          block.metadata.numberingDefinition = cloneNumberingDefinition(definition)
          block.metadata.numberingListId = id
          if (!['numbered', 'bullet', 'checklist'].includes(block.type)) block.metadata.numberingLevel = targetLevel
          if (preset) block.list = { id, preset }
        }
      }
      return selection
    }
    case 'doc.command.change-list-type':
    case 'doc.command.set-block-type': {
      if (command.id === 'doc.command.change-list-type' && !isListPreset(command.listType)) throw new RangeError('Unknown list preset')
      const explicit = command.id === 'doc.command.change-list-type' ? command.listType : undefined
      const type = command.id === 'doc.command.set-block-type' ? command.type : listKind(command.listType)
      if (type === DocBlockType.Code || type === DocBlockType.Callout || type === DocBlockType.Columns) throw new RangeError('结构容器需要使用高级块命令创建。')
      const level = command.id === 'doc.command.set-block-type' ? command.level : undefined
      const isList = type === DocBlockType.Bullet || type === DocBlockType.Numbered || type === DocBlockType.Checklist
      const tableScope = command.id === 'doc.command.set-block-type' ? command.tableScope : undefined
      if (tableScope !== undefined && !isList) throw new RangeError('表格单元格范围仅用于列表类型。')
      const targets = paragraphCommandTargets(model, selection, tableScope)
      if (isList) for (const target of targets) assertParagraphFormatTarget(model, target, context)
      const toggleOff = !explicit && isList && targets.length > 0 && targets.every((target) => {
        const block = blockAtPoint(model, target)
        if (type === DocBlockType.Checklist) return block?.type === DocBlockType.Checklist
        if (type === DocBlockType.Numbered) return orderedNumberingParagraph(block)
        return !!block && block.type !== DocBlockType.Checklist && blockHasNumbering(block) && !orderedNumberingParagraph(block)
      })
      let list: DocumentBlock['list']
      let adjacent: DocumentBlock | undefined
      if (!toggleOff && (type === DocBlockType.Bullet || type === DocBlockType.Numbered)) {
        const first = targets[0], last = targets.at(-1)
        if (!explicit && targets.length === 1 && first && last) {
          const before = blockContainer(model, first), after = blockContainer(model, last)
          const left = before.indexOf(blockAtPoint(model, first)!), right = after.indexOf(blockAtPoint(model, last)!)
          adjacent = [before[left - 1], after[right + 1]].find(block => block && (block.list || blockNumberingDefinition(block))
            && (type === DocBlockType.Numbered ? orderedNumberingParagraph(block) : block.type !== DocBlockType.Checklist && !orderedNumberingParagraph(block)))
        }
        list = adjacent?.list ?? (adjacent && blockNumberingDefinition(adjacent) ? undefined : { id: documentId('list'), preset: explicit ?? (type === DocBlockType.Bullet ? 'BULLET_LIST' : 'ORDER_LIST') })
      }
      // Univer switchParagraphBullet adopts a neighbor only for a single selected paragraph.
      const checklistListId = type === DocBlockType.Checklist && !toggleOff
        ? (targets.length === 1 ? adjacentChecklistId(model, targets[0]) : undefined) ?? documentId('checklist')
        : undefined
      selection = replaceImportedNumberingMarkers(model, targets, selection, context)
      targets.forEach((target) => {
        const block = blockAtPoint(model, target)
        if (!block) return
        if (!isList) {
          block.type = type
          delete block.metadata.namedStyleType
          block.level = type === DocBlockType.Paragraph ? 0 : level ?? 0
          clearBlockNumbering(block)
          delete block.checklist
          if (type === DocBlockType.Heading) block.runs = block.runs.map((run) => ({ ...run, bold: true, fontSize: level === 1 ? 24 : level === 2 ? 18 : 14 }))
          if (type === DocBlockType.Paragraph) block.runs = block.runs.map((run) => ({ ...run, bold: false, fontSize: 11 }))
          return
        }
        const listDepth = blockHasNumbering(block) ? blockNumberingLevelIndex(block) : 0
        const headingLevel = block.type === DocBlockType.Heading ? block.level
          : DOCUMENT_NAMED_PARAGRAPH_STYLES[block.metadata.namedStyleType as DocumentNamedParagraphStyle]?.level ?? 0
        clearBlockNumbering(block)
        if (toggleOff) {
          block.type = headingLevel > 0 ? 'heading' : 'paragraph'
          block.level = headingLevel
          delete block.checklist
          return
        }
        if (type === DocBlockType.Checklist) {
          block.type = 'checklist'
          block.level = listDepth
          block.checklist = { listId: checklistListId!, checked: false }
          return
        }
        block.type = headingLevel > 0 ? 'heading' : type
        block.level = headingLevel > 0 ? headingLevel : listDepth
        if (adjacent) copyBlockNumbering(adjacent, block)
        if (list) block.list = { ...list }
        const nextDepth = Math.min(blockListLevel(block).maximum, listDepth)
        if (block.type === DocBlockType.Heading) block.metadata.numberingLevel = nextDepth
        if (block.type !== DocBlockType.Heading) block.level = nextDepth
        delete block.checklist
      })
      return selection
    }
    case 'doc.command.insert-page-break': {
      const split = replaceSelectionText(model, selection, '\n')
      const container = blockContainer(model, split.focus)
      const index = container.findIndex((block) => block.id === (split.focus.cellBlockId ?? split.focus.blockId))
      if (split.focus.row == null) container.splice(index, 0, { ...createParagraph(), type: 'pageBreak', runs: [] })
      return split
    }
    case 'doc.command.insert-column-break': return insertBreakBlock(model, selection, 'columnBreak')
    case 'doc.command.insert-section-break': return insertBreakBlock(model, selection, 'sectionBreak', command.type)
    case 'doc.command.create-table':
    case 'doc.command.insert-table': {
      const draft = cloneModel(model)
      const fieldIds = new Set(documentTextFieldRanges(model).map(range => range.field.id))
      let input = selection
      if (command.offset !== undefined) input = collapsedSelection(documentPointAtClampedBodyOffset(draft, command.offset))
      else if (command.position === 'documentEnd') {
        let at = draft.blocks.length
        while (at > 0 && ['pageBreak', 'columnBreak', 'sectionBreak'].includes(draft.blocks[at - 1]!.type)) at--
        const last = draft.blocks[at - 1], target = last && textTargets(draft).find(candidate => candidate.blockId === last.id && candidate.row === undefined)
        if (target) input = collapsedSelection({ ...target, offset: runText(last!.runs).length })
        else {
          const paragraph = createParagraph(); draft.blocks.splice(at, 0, paragraph)
          input = collapsedSelection({ blockId: paragraph.id, offset: 0 })
        }
      } else if (command.position === 'offset') input = collapsedSelection(selection.focus)
      const block = createDocumentTableBlock(draft, command, orderedSelection(draft, input).start, sourceModel)
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(draft, input))
      const collapsed = replaceSelectionText(draft, input, '')
      const inserted = insertDocumentBlocksAtPoint(draft, collapsed.focus, [block])
      for (const id of inserted.transformedFieldIds) fieldIds.add(id)
      const next = documentTableSelectionForCell(draft, block.id, 0, 0)
      reconcileDocumentTableAnchors(model, draft, next, fieldIds)
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, draft))
      Object.assign(model, draft)
      return next
    }
    case 'doc.command.insert-image': {
      const image = normalizeDocumentImage({ ...command.image, height: command.image.height === 0 ? command.image.width * 0.625 : command.image.height })
      const imageId = command.imageId ?? documentId('image'), point = orderedSelection(model, selection).end
      if (command.imageId !== undefined) {
        if (!command.imageId.trim() || documentImageEntries(model).some(entry => entry.imageId === command.imageId)) throw new RangeError('图片身份重复或无效。')
      }
      if (command.paragraphMenuPlacement === 'below') {
        const run = createRun(DOCUMENT_IMAGE_ATOM, marksAtPoint(model, point)); setDocumentImageAtom(run, imageId, image)
        const paragraph = createParagraph(); paragraph.runs = [run]
        return insertBlocks(model, collapsedSelection({ ...point, offset: runText(runsForTarget(model, point)).length }), [paragraph])
      }
      const next = replaceSelectionText(model, selection, DOCUMENT_IMAGE_ATOM, { metadata: { imageAtom: { version: 1, imageId, image } } })
      const inserted = documentImageEntries(model).find(entry => entry.imageId === imageId)
      if (!inserted?.inline) throw new RangeError('图片原子插入未产生合法运行。')
      setDocumentImageAtom(inserted.inline.run, imageId, image)
      return next
    }
    case 'doc.command.insert-divider':
    case 'doc.command.horizontal-line': {
      if (command.afterBlockId !== undefined) return insertDocumentHorizontalLineAfter(model, command.afterBlockId, context)
      if (selection.tableSelection) throw new RangeError('分隔线需要文字插入位置。')
      const divider = createParagraph()
      divider.type = 'divider'
      divider.runs = []
      divider.style = { ...divider.style, spaceAfter: 10 * 4 / 3 }
      divider.metadata.documentDividerBorder = { ...DOCUMENT_HORIZONTAL_LINE_BORDER }
      return insertBlocks(model, selection, [divider], { activeControlId: command.activeContentControlId })
    }
    case 'doc.command.insert-embedded-unit': {
      const anchor = readOfficeEmbeddedAnchor(command.anchor)
      if (!anchor || !command.blockId || findDocumentBlock(model, command.blockId) || selection.tableSelection) {
        throw new RangeError('嵌入块的标识或插入位置无效。')
      }
      const block = createParagraph('嵌入文档 · ' + anchor.childId)
      block.id = command.blockId
      block.style = { ...block.style, spaceBefore: 8, spaceAfter: 8 }
      block.metadata[OFFICE_EMBEDDED_DOC_BLOCK] = anchor
      return insertBlocks(model, selection, [block], { activeControlId: command.activeContentControlId })
    }
    case 'doc.command.paste-blocks': {
      const blocks = copyDocumentBlocksForPaste(command.blocks,
        { source: sourceModel, destination: model, permission: context }, command.isolateNumbering)
      const bookmarks = takeDocumentPasteBookmarks(blocks)
      const paragraph = blocks.length === 1 && blocks[0]?.type === DocBlockType.Paragraph ? blocks[0] : undefined
      const text = paragraph && runText(paragraph.runs)
      if (paragraph && paragraph.metadata[OFFICE_EMBEDDED_DOC_BLOCK] === undefined
        && !(command.isolateNumbering && blockHasNumbering(paragraph)) && text !== undefined && !/[\r\n]/.test(text)) {
        const { start } = orderedSelection(model, selection)
        const fields = documentTextFields(paragraph)
        const next = replaceSelectionText(model, selection, text, undefined, { activeControlId: command.activeContentControlId }, paragraph.runs)
        const destination = blockAtPoint(model, next.focus)
        if (!destination) throw new RangeError('行内粘贴的真实文字段落已不存在。')
        insertDocumentTextFields(destination, fields, start.offset, documentNoteReferenceOffsets(paragraph.runs))
        publishDocumentPasteBookmarks(model, bookmarks, { source: paragraph, blockId: destination!.id, offset: start.offset })
        return next
      }
      const next = insertBlocks(model, selection, blocks, { activeControlId: command.activeContentControlId })
      publishDocumentPasteBookmarks(model, bookmarks)
      return next
    }
    case 'doc.command.table-tab': return moveTableCell(model, selection, command.direction, context)
    case 'doc.command.set-section-header-footer': {
      const candidate = cloneModel(model)
      applySectionHeaderFooter(candidate, command.sectionId, command.patch, context)
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedStories(model, candidate))
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
      model.sectionHeaderFooters = candidate.sectionHeaderFooters
      model.contentControls = candidate.contentControls
      model.comments = candidate.comments
      model.metadata = candidate.metadata
      return selection
    }
    case 'doc.command.set-section-setup':
      applyDocumentSectionSetupPatch(model, command.sectionId, command.patch)
      return selection
    case 'doc.command.refresh-header-footer-fields':
    case 'doc.command.update-selected-fields': {
      const plan = prepareDocumentStoryFieldRefresh(model, { locale: command.locale, timestamp: command.timestamp,
        onOpen: command.onOpen,
        ...(command.id === 'doc.command.update-selected-fields' ? { stories: command.stories ?? [],
          bodySelection: command.bodySelection ?? (!command.stories?.length ? selection : undefined) } : {}) }, context, selection)
      if (plan) {
        model.sectionHeaderFooters = plan.sectionHeaderFooters
        if (plan.blocks) model.blocks = plan.blocks
        if (Object.hasOwn(plan, 'contentControls')) model.contentControls = plan.contentControls
        if (Object.hasOwn(plan, 'comments')) model.comments = plan.comments
        if (Object.hasOwn(plan, 'footnotes')) model.footnotes = plan.footnotes
        if (Object.hasOwn(plan, 'endnotes')) model.endnotes = plan.endnotes
      }
      return plan?.selection ?? selection
    }
    case 'doc.command.insert-page-field': {
      const candidate = cloneModel(model)
      insertSectionPageField(candidate, command.sectionId, command.story, command.field, command)
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedStories(model, candidate))
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
      model.sectionHeaderFooters = candidate.sectionHeaderFooters
      model.contentControls = candidate.contentControls
      model.comments = candidate.comments
      return selection
    }
    case 'doc.command.insert-table-of-contents': {
      const blocks = prepareDocumentTocInsertion(model, selection, command, context)
      const candidate = cloneModel(model)
      const next = insertBlocks(candidate, selection, blocks, { activeControlId: command.activeContentControlId })
      ensureDocumentTocSourceBookmarks(candidate, documentTocIdAtBlock(blocks[0]))
      validateDocumentContentControlRanges(candidate)
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', documentTocMutationEntityIds(model,
        { model: candidate, blocks: candidate.blocks, changed: true }).map(id => ({ scope: 'entity' as const, id })))
      Object.assign(model, candidate)
      return next
    }
    case 'doc.command.update-table-of-contents':
    case 'doc.command.delete-table-of-contents': {
      const action = command.id === 'doc.command.delete-table-of-contents' ? 'delete' : command.mode
      const plan = prepareDocumentTocAction(model, selection, command.tocId, action,
        command.id === 'doc.command.update-table-of-contents' ? command.pageNumbers ?? {} : {}, context, command.timestamp,
        command.preserveInputSelection === true, command.id === 'doc.command.update-table-of-contents' ? command.pageLocations : undefined)
      if (!plan.changed) return selection
      if (command.id === 'doc.command.update-table-of-contents' && command.mode === 'pageNumbersOnly') {
        applyDocumentTocPageNumberUpdate(model, plan)
        return plan.selection ?? selection
      }
      applyDocumentTocMutation(model, plan)
      return plan.selection ?? selection
    }
    case 'doc.command.set-document-permission-rules':
      validateDocumentPermissionRules(command.rules)
      model.permissionRules = command.rules.map(rule => ({ ...rule, userIds: [...rule.userIds],
        ...(rule.exceptUserIds === undefined ? {} : { exceptUserIds: [...rule.exceptUserIds] }) }))
      return selection
  }
  throw new TypeError(`未注册的文档编辑命令：${command.id}`)
}

function cloneDocumentSelectionForHost(selection: DocumentSelection): DocumentSelection {
  return { anchor: { ...selection.anchor }, focus: { ...selection.focus }, ...(selection.tableSelection ? { tableSelection: { ...selection.tableSelection, range: { ...selection.tableSelection.range } } } : {}) }
}

export function selectedTargets(model: DocumentModel, selection: DocumentSelection): TextTarget[] {
  return targetsForSelection(model, selection, false)
}

function targetsForSelection(model: DocumentModel, selection: DocumentSelection, includeEndBoundary: boolean): TextTarget[] {
  if (selection.tableSelection) return documentTableSelectedTextTargets(model, selection.tableSelection)
  const { start, end } = orderedSelection(model, selection)
  const targets = textTargets(model)
  const first = targets.findIndex((target) => sameTarget(target, start))
  const last = targets.findIndex((target) => sameTarget(target, end))
  if (first < 0 || last < first) return []
  // Paragraph formatting uses a half-open range. A caret at offset zero still targets its own paragraph.
  const excludesLast = !includeEndBoundary && last > first && end.offset === 0
  return targets.slice(first, last + (excludesLast ? 0 : 1))
}

export function graphemeOffsets(text: string): number[] {
  const offsets = Array.from(new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(text), (part) => part.index)
  offsets.push(text.length)
  return offsets
}

function deleteContent(model: DocumentModel, selection: DocumentSelection, direction: -1 | 1, context: DocumentPermissionContext, controlEdit: ContentControlRangeEditOptions = {}, granularity: 'character' | 'word' = 'character'): DocumentSelection {
  if (!selectionCollapsed(selection)) return replaceSelectionText(model, selection, '', undefined, controlEdit)
  const point = clampPoint(model, selection.focus)
  const text = runText(runsForTarget(model, point))
  let next: number | undefined
  if (granularity === 'word') {
    const wordOffset = documentNextWordBoundaryOffset(text, point.offset, direction === -1 ? 'left' : 'right')
    if (wordOffset !== point.offset) next = wordOffset
  } else {
    const offsets = graphemeOffsets(text)
    next = direction === -1 ? offsets.filter((offset) => offset < point.offset).at(-1) : offsets.find((offset) => offset > point.offset)
  }
  if (next != null) {
    const active = controlEdit.activeControlId && model.contentControls?.find(control => control.id === controlEdit.activeControlId)
    const inside = active && active.blockId === (point.cellBlockId ?? point.blockId)
      && Math.min(point.offset, next) >= active.startOffset && Math.max(point.offset, next) <= active.endOffset
    return replaceSelectionText(model, { anchor: point, focus: { ...point, offset: next } }, '', undefined, inside ? controlEdit : {})
  }

  const container = blockContainer(model, point)
  const block = blockAtPoint(model, point)
  const index = container.findIndex((candidate) => candidate.id === block?.id)
  const neighbor = container[index + direction]
  if (neighbor && (readOfficeEmbeddedDocBlock(neighbor.metadata) || ['image', 'divider', 'pageBreak', 'columnBreak', 'sectionBreak'].includes(neighbor.type))) {
    return deleteDocumentPublicRangePlan(model, { textRanges: [], removeBlockIds: [neighbor.id], merges: [], emptyNotes: [] }, collapsedSelection(point), context)
  }
  if (neighbor && !isDocumentStructuredBlock(neighbor) && !['table', 'image', 'divider', 'pageBreak', 'columnBreak', 'sectionBreak'].includes(neighbor.type)) {
    const neighborPoint = pointForBlock(point, neighbor, direction === -1 ? runText(neighbor.runs).length : 0)
    return replaceSelectionText(model, { anchor: point, focus: neighborPoint }, '')
  }
  return selection
}

function formatText(model: DocumentModel, selection: DocumentSelection, patch: RunPatch | ((run: DocumentRun) => RunPatch)): void {
  if (typeof patch !== 'function') validateDocumentRunPatch(patch)
  assertDocumentTextSelectionEditable(model, selection)
  const { start, end } = orderedSelection(model, selection)
  // Typing marks at a caret are session state; an empty range must not rewrite persistent run IDs.
  if (!selection.tableSelection && sameTarget(start, end) && start.offset === end.offset) return
  const updates = selectedTargets(model, selection).flatMap((target) => {
    const runs = runsForTarget(model, target)
    const from = !selection.tableSelection && sameTarget(target, start) ? start.offset : 0
    const to = !selection.tableSelection && sameTarget(target, end) ? end.offset : runText(runs).length
    const changed = selection.tableSelection && !runText(runs).length
      ? runs.map(run => run.metadata?.note || run.metadata?.noteReference || run.metadata?.latexFormula || documentImageAtom(run) ? run : applyRunPatch(run, typeof patch === 'function' ? patch(run) : patch))
      : formatDocumentRunRange(runs, from, to, patch)
    if (JSON.stringify(runs) === JSON.stringify(changed)) return []
    const block = blockAtPoint(model, target)
    return block ? [{ block, target, runs: changed }] : []
  })
  for (const update of updates) {
    update.block.runs = update.runs
    delete update.block.metadata.html
    if (update.target.row !== undefined) {
      const container = findDocumentBlock(model, update.target.blockId)
      if (container) delete container.metadata.html
    }
  }
}

function insertBlocks(model: DocumentModel, selection: DocumentSelection, blocks: DocumentBlock[], controlEdit: ContentControlRangeEditOptions = {}): DocumentSelection {
  if (!blocks.length) return selection
  selection = documentEmbeddedTextSelection(model, selection)
  const selectedBlock = selectionCollapsed(selection) && blockAtPoint(model, selection.focus)
  if (selectedBlock && readOfficeEmbeddedDocBlock(selectedBlock.metadata)) {
    assertDocumentTextSelectionEditable(model, selection)
    const point = clampPoint(model, selection.focus), container = blockContainer(model, point), tail = createParagraph()
    container.splice(container.indexOf(selectedBlock) + (point.offset > 0 ? 1 : 0), 0, ...blocks, tail)
    return collapsedSelection(pointForBlock(point, tail, 0))
  }
  const { start, end } = orderedSelection(model, selection)
  const tail = createParagraph()
  const controlPlan = { ...model, contentControls: getDocumentContentControls(model) }
  if (sameTarget(start, end)) {
    transformContentControlsForBlockEdit(controlPlan, start.cellBlockId ?? start.blockId, start.offset, end.offset, 0, {
      blockId: tail.id, firstBreakOffset: start.offset, lastParagraphOffset: start.offset,
    }, false, controlEdit)
  }
  const collapsed = replaceSelectionText(model, selection, '', undefined, controlEdit)
  const point = collapsed.focus
  const block = blockAtPoint(model, point)
  if (!block) return collapsed
  const container = blockContainer(model, point)
  const index = container.findIndex((candidate) => candidate.id === block.id)
  tail.style = { ...block.style }
  tail.runs = sliceRuns(block.runs as DocumentRun[], point.offset)
  transformDocumentTextFieldsForBlockRangeEdit([block], point.offset, point.offset, '\n', [block, tail], undefined, model)
  if (sameTarget(start, end) && model.contentControls) model.contentControls = controlPlan.contentControls
  setTargetRuns(model, point, sliceRuns(block.runs as DocumentRun[], 0, point.offset))
  container.splice(index + 1, 0, ...blocks, tail)
  return collapsedSelection(pointForBlock(point, tail, 0))
}

export function documentFlowBreakTarget(model: DocumentModel, selection: DocumentSelection):
  { allowed: true; sectionId: string } | { allowed: false; reason: string } {
  const { anchor: start, focus: end } = selection
  if (selection.tableSelection || start.row != null || end.row != null || !model.blocks.some(block => block.id === start.blockId)
    || start.blockId !== end.blockId && !model.blocks.some(block => block.id === end.blockId)) {
    return { allowed: false, reason: '分节符和分栏符需要位于顶层正文。' }
  }
  const sectionId = sectionIdForBlock(model, start.blockId)
  if (start.blockId !== end.blockId && sectionId !== sectionIdForBlock(model, end.blockId)) return { allowed: false, reason: '分节符和分栏符的选区不能跨节。' }
  return { allowed: true, sectionId }
}

function insertBreakBlock(model: DocumentModel, selection: DocumentSelection, type: 'columnBreak' | 'sectionBreak', sectionType?: DocumentSectionBreakType): DocumentSelection {
  if (type === DocBlockType.SectionBreak && !['unspecified', 'nextPage', 'continuous', 'nextColumn', 'evenPage', 'oddPage'].includes(sectionType ?? '')) {
    throw new RangeError('分节符类型无效。')
  }
  const target = documentFlowBreakTarget(model, selection)
  if (!target.allowed) throw new RangeError(target.reason)
  const { sectionId } = target
  const split = replaceSelectionText(model, selection, '\n', undefined, { explicitFlowBreak: true })
  const index = model.blocks.findIndex((block) => block.id === split.focus.blockId)
  if (index < 0) throw new RangeError('新分节或分栏的位置已失效。')
  const marker = createParagraph()
  marker.type = type
  marker.runs = []
  if (type === DocBlockType.SectionBreak && sectionType) {
    // Word section properties own the independent page and column geometry.
    // See ONLYOFFICE core 17bd0351, SectionProperty.cpp, CSectionProperty.
    const setup = cloneModel(documentSectionSetup(model, sectionId))
    delete setup.pageNumberStart
    delete setup.sectionStart
    marker.sectionBreak = { type: sectionType, setup }
  }
  model.blocks.splice(index, 0, marker)
  return split
}

function moveTableCell(model: DocumentModel, selection: DocumentSelection, direction: -1 | 1, context: DocumentPermissionContext): DocumentSelection {
  const point = selection.focus, view = selection.tableSelection
  if (!view && point.row == null) return selection
  const block = findDocumentBlock(model, view?.tableId ?? point.blockId)
  const table = block && tableForBlock(block)
  if (!table) return selection
  const grid = documentTableGrid(table), owner = view
    ? grid.cellAt(direction === 1 ? view.range.endRow : view.range.startRow, direction === 1 ? view.range.endColumn : view.range.startColumn)
    : grid.storedCell(point.row!, point.col ?? 0)
  const nextIndex = grid.anchors.findIndex(candidate => candidate === owner) + direction
  if (!owner || nextIndex < 0) return selection
  if (nextIndex >= grid.anchors.length) {
    if (direction === -1) return selection
    executeDocumentTableCommand(model, selection, { id: 'doc.command.table-insert-row', tableId: block!.id, position: 'after', row: grid.rowCount - 1 }, context)
    return documentTableSelectionForCell(model, block!.id, grid.rowCount, 0)
  }
  const next = grid.anchors[nextIndex]!
  const ids = documentTableDescendantIds(documentTableCellBlocks(next.cell)), target = textTargets(model).find(candidate => ids.has(candidate.cellBlockId ?? candidate.blockId))
  return target ? collapsedSelection({ ...target, offset: 0 })
    : createDocumentTableViewSelection(model, block!.id, { startRow: next.row, endRow: next.row + next.rowSpan - 1,
      startColumn: next.column, endColumn: next.column + next.colSpan - 1 }, 'cell', undefined, selection)
}
