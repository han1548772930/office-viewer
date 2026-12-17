import { DocRevisionKind, isDocumentRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel, InlineRun } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentBookmarkMetadata } from '../model/document-bookmark-anchors'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { createRun, runText } from '../model/document-model'
import { paragraphRevisionBlockId, refreshDocumentParagraphRevisionWordCount } from '../model/document-paragraph-revisions'
import { assertDocumentReviewUnlocked } from '../model/document-review-protection'
import { canTrackDocumentInlineRuns, documentPendingRevisionCount, documentRevisionState, markDocumentRevisionDecision, setDocumentRevisionState,
  type DocumentRevisionState, type DocumentTrackedRevision } from '../model/document-revisions'
import { DOCUMENT_STORY_KEYS } from '../model/document-story'
import { documentTextFieldRanges } from '../model/document-text-fields'
import { assertDocumentPermission, permissionTargetsForBlock, type DocumentPermissionContext } from '../permissions/document-permissions'
import type { DocumentComparisonGranularity } from './document-review-diff'
import { comparisonRecord, documentComparisonPageProperties } from './document-review-comparison-properties'
import { assertDocumentParagraphComparisonPermission, planDocumentBodyParagraphComparison } from './document-review-comparison-paragraphs'
import { pairDocumentComparisonParagraphs, unsupportedComparisonContent } from './document-review-comparison-structure'
import { applyDocumentComparisonHosts } from './document-review-comparison-hosts'
import { compareDocumentComparisonNoteRuns, documentComparisonNoteBodyRuns, documentComparisonRunsWithoutMatchedNotes, documentComparisonPairedNoteParagraphs } from './document-review-comparison-notes'
import { compareDocumentComparisonRuns, sameComparisonRuns, type ComparisonAuthor } from './document-review-comparison-text'
import { documentNoteBodyMarkerCollection, setDocumentNoteBodyMarkers, type DocumentNoteBodyMarkerCollection } from '../model/document-note-body-marker'

export type DocumentComparisonMode = 'compare' | 'combine'
export interface DocumentComparisonOptions {
  granularity?: DocumentComparisonGranularity
  /** Comparison resolves destination revisions before producing the new diff; combining keeps them. */
  acceptExistingChanges?: boolean
  /** Name applied only to newly detected differences. Existing authors remain attached when combining. */
  reviewer?: string
}
export interface DocumentComparisonResult { changed: boolean; insertions: number; deletions: number; acceptedExisting: number }

const limits = { paragraphs: 1000, structure: 5000, textUnits: 120_000, alignmentCells: 800_000, operations: 4000 }

function plainRuns(runs: readonly InlineRun[]): void {
  if (!canTrackDocumentInlineRuns(runs, true) || runs.some(run => run.href || run.metadata?.link || run.metadata?.univerBodyHyperlinkSource
    || run.metadata?.univerBodyCustomBlock || run.metadata?.univerBodyDrawingSource)) throw unsupportedComparisonContent()
}

function assertComparisonAuthor(author: ComparisonAuthor): void {
  if (typeof author.author !== 'string' || new TextEncoder().encode(author.author).length > 1024 || /\p{Cc}/u.test(author.author)
    || author.date !== undefined && (typeof author.date !== 'string' || new TextEncoder().encode(author.date).length > 64 || /\p{Cc}/u.test(author.date))) {
    throw new TypeError('修订作者或日期无效。')
  }
}

function nonempty(value: unknown): boolean { return Array.isArray(value) && value.length !== 0 }

function assertComparisonDocument(model: DocumentModel, state: DocumentRevisionState): void {
  if (state.unresolved.length) throw new Error('文档含有尚不能比较或合并的原生修订。')
  if (state.paragraphFormats?.length) throw new Error('请先处理段落格式修订；比较或合并尚不能保留多分支的原属性历史。')
  if (documentPendingRevisionCount(state) > limits.operations) throw new RangeError('文档比较超过修订预算。')
  const retainedBody = comparisonRecord(comparisonRecord(model.metadata?.univerBodySource).body)
  if (model.contentControls?.length || model.customXmlParts?.length || model.shapes?.length || model.charts?.length || model.watermark
    || Object.keys(model.comments ?? {}).length || Object.keys(model.footnotes ?? {}).length || Object.keys(model.endnotes ?? {}).length
    || documentStoredBlockHosts(model).some(host => host.blocks.length) || documentBookmarkMetadata(model.metadata).length
    || nonempty(comparisonRecord(model.metadata?.nativeBookmarkSource).unmapped) || nonempty(comparisonRecord(model.metadata?.nativeStoryOwnerSource).unmapped)
    || nonempty(model.metadata?.nativeDocumentDrawings) || model.metadata?.documentMailMergeConnection
    || Object.values(model.sectionHeaderFooters ?? {}).some(section => section.pageFields?.length || DOCUMENT_STORY_KEYS.some(key => section[key]))
    || [retainedBody.customRanges, retainedBody.customDecorations, retainedBody.docxRawBlocks].some(nonempty)
    || documentTextFieldRanges(model).length) throw unsupportedComparisonContent()
}

function comparisonBody(model: DocumentModel, paragraphs: readonly DocumentBlock[], state: DocumentRevisionState, spendText: (units: number) => void,
  stableNotes: ReadonlySet<string>): Map<string, DocumentTrackedRevision[]> {
  const ids = new Set<string>(), revisionIds = new Set<string>()
  for (const block of paragraphs) {
    ids.add(block.id)
    const runs = documentComparisonNoteBodyRuns(model, block.runs)
    plainRuns(stableNotes.has(block.id) ? documentComparisonRunsWithoutMatchedNotes(model, runs) : runs)
    for (const run of block.runs) spendText(run.text.length)
  }
  const changes = new Map<string, DocumentTrackedRevision[]>()
  for (const change of state.changes) {
    if (!ids.has(change.blockId) || !change.id || revisionIds.has(change.id) || !isDocumentRevisionKind(change.kind)) {
      throw new Error('待处理修订无法定位。')
    }
    assertComparisonAuthor(change); revisionIds.add(change.id)
    if (change.kind === DocRevisionKind.Deletion) {
      if (!change.runs.length || !runText(change.runs)) throw new Error('待处理的删除修订没有正文。')
      plainRuns(change.runs)
      for (const run of change.runs) spendText(run.text.length)
    }
    const list = changes.get(change.blockId) ?? []
    list.push(change); changes.set(change.blockId, list)
  }
  return changes
}

/** Prepare all paragraph changes on the transaction candidate before touching
 * any block or replacing revision state. The active file keeps its identity,
 * layout, permissions, tracking setting and native part ownership. */
export function applyDocumentComparison(candidate: DocumentModel, revised: DocumentModel, mode: DocumentComparisonMode,
  options: DocumentComparisonOptions, permission: DocumentPermissionContext, now = new Date().toISOString()): DocumentComparisonResult {
  if (documentStoredBlockHosts(candidate).length || documentStoredBlockHosts(revised).length
    || [candidate, revised].some(model => Object.keys(model.footnotes ?? {}).length || Object.keys(model.endnotes ?? {}).length || model.noteSettings)
    || [candidate, revised].some(model => Object.values(model.sectionHeaderFooters ?? {}).some(section =>
      DOCUMENT_STORY_KEYS.some(story => section[story] || section.storyContent?.[story]) || section.pageFields?.length))) {
    return applyDocumentComparisonHosts(candidate, revised, mode, options, permission, now, limits, applyDocumentComparisonScope)
  }
  return applyDocumentComparisonScope(candidate, revised, mode, options, permission, now)
}

function applyDocumentComparisonScope(candidate: DocumentModel, revised: DocumentModel, mode: DocumentComparisonMode,
  options: DocumentComparisonOptions, permission: DocumentPermissionContext, now: string): DocumentComparisonResult {
  const granularity = options.granularity ?? 'word'
  if ((mode !== 'compare' && mode !== 'combine') || (granularity !== 'word' && granularity !== 'character')) throw new TypeError('文档比较方式无效。')
  if (options.acceptExistingChanges !== undefined && typeof options.acceptExistingChanges !== 'boolean'
    || options.reviewer !== undefined && typeof options.reviewer !== 'string') throw new TypeError('文档比较选项无效。')
  assertDocumentReviewUnlocked(candidate)
  assertDocumentPermission(candidate.permissionRules ?? [], permission, 'view')
  assertDocumentPermission(candidate.permissionRules ?? [], permission, 'edit')
  const originalState = documentRevisionState(candidate), revisedState = documentRevisionState(revised)
  if (mode === 'compare' && documentPendingRevisionCount(originalState) && options.acceptExistingChanges !== true) {
    throw new Error('比较前需要确认接受原稿中已有的修订。')
  }
  assertComparisonDocument(candidate, originalState); assertComparisonDocument(revised, revisedState)
  if (candidate.blocks.length > limits.paragraphs || revised.blocks.length > limits.paragraphs) throw new RangeError('文档比较超过段落预算。')
  if (!equivalentModelData(documentComparisonPageProperties(candidate), documentComparisonPageProperties(revised))) {
    throw new Error('文档的默认样式、页面或节设置不同，尚不能保真比较或合并。')
  }
  let units = 0, cells = 0
  const spendText = (count: number) => { if ((units += count) > limits.textUnits) throw new RangeError('文档正文超出比较预算。') }
  const spendCells = (count: number) => { if ((cells += count) > limits.alignmentCells) throw new RangeError('文本对齐超出比较预算。') }
  const fileAuthor = [revised.metadata?.lastModifiedBy, revised.metadata?.creator]
    .find(value => typeof value === 'string' && value.trim())
  const reviewer = options.reviewer?.trim() || (typeof fileAuthor === 'string' ? fileAuthor.trim() : undefined)
  const author = { author: reviewer || permission.userId, ...(reviewer ? {} : { authorId: permission.userId }), date: now }
  assertComparisonAuthor(author)
  for (const state of [originalState, revisedState]) for (const change of state.paragraphs ?? []) {
    assertComparisonAuthor(change)
    if (change.kind === DocRevisionKind.Deletion) for (const run of change.block.runs) spendText(run.text.length)
  }
  if (mode === 'compare' && originalState.paragraphs?.length) {
    assertDocumentParagraphComparisonPermission(candidate, originalState.paragraphs.flatMap(change => change.kind === DocRevisionKind.Deletion
      ? [paragraphRevisionBlockId(change), change.beforeBlockId] : [change.blockId]), permission)
  }
  const structure = planDocumentBodyParagraphComparison(candidate, revised, originalState, revisedState, mode === 'combine', author, permission)
  const paragraphs = structure?.pairs ?? pairDocumentComparisonParagraphs(candidate, revised, limits.structure)
  if (paragraphs.length > limits.paragraphs || (structure?.blocks.length ?? 0) > limits.paragraphs) throw new RangeError('文档比较超过段落预算。')
  const stableNotes = documentComparisonPairedNoteParagraphs(candidate, revised, paragraphs)
  const originalByBlock = comparisonBody(candidate, structure ? candidate.blocks : paragraphs.map(pair => pair.block), originalState, spendText, stableNotes)
  const revisedByBlock = comparisonBody(revised, structure ? revised.blocks : paragraphs.map(pair => pair.revised), revisedState, spendText, stableNotes)
  const paragraphChanges = structure?.paragraphs ?? []
  const changes: DocumentTrackedRevision[] = [], updates: Array<{ block: DocumentBlock; runs: InlineRun[]; bodyMarkers?: DocumentNoteBodyMarkerCollection; containingTables: readonly DocumentBlock[] }> = []
  for (const { block, revised: other, containingTables } of paragraphs) {
    const oldChanges = originalByBlock.get(block.id) ?? [], sourceChanges = revisedByBlock.get(other.id) ?? []
    const oldRuns = documentComparisonNoteBodyRuns(candidate, block.runs), sourceRuns = documentComparisonNoteBodyRuns(revised, other.runs)
    let operations = changes.length + paragraphChanges.length
    const compareOptions = { combine: mode === 'combine', granularity, author, spendCells, spendOperations: (count: number) => {
      if ((operations += count) > limits.operations) throw new RangeError('生成的修订超出比较预算。')
    } }
    const output: ReturnType<typeof compareDocumentComparisonNoteRuns> = stableNotes.has(block.id)
      || documentNoteBodyMarkerCollection(block) !== undefined || documentNoteBodyMarkerCollection(other) !== undefined
      ? compareDocumentComparisonNoteRuns(candidate, revised, oldRuns, sourceRuns, oldChanges, sourceChanges, block.id, compareOptions, block, other)
      : compareDocumentComparisonRuns(oldRuns, sourceRuns, oldChanges, sourceChanges, block.id, compareOptions)
    const updateText = !sameComparisonRuns(block.runs, output.runs)
      || !equivalentModelData(documentNoteBodyMarkerCollection(block), output.bodyMarkers)
    if (updateText || !equivalentModelData(oldChanges, output.changes)) {
      const targets = permissionTargetsForBlock(candidate, block.id)
      assertDocumentPermission(candidate.permissionRules ?? [], permission, 'view', targets)
      assertDocumentPermission(candidate.permissionRules ?? [], permission, 'edit', targets)
    }
    if (updateText) updates.push({ block, containingTables, bodyMarkers: output.bodyMarkers,
      runs: output.runs.length ? output.runs : [oldRuns[0] ? { ...oldRuns[0], text: '' } : createRun()] })
    for (const change of output.changes) changes.push(change)
  }
  if (paragraphChanges.length > limits.operations) throw new RangeError('生成的修订超出比较预算。')
  const structuralChange = !equivalentModelData(originalState.paragraphs ?? [], paragraphChanges)
  const changed = structuralChange || updates.length > 0 || !equivalentModelData(originalState.changes, changes)
  if (changed) {
    setDocumentRevisionState(candidate, { ...originalState, changes, paragraphs: paragraphChanges.length ? paragraphChanges : undefined })
    if (structure) candidate.blocks = structure.blocks
    for (const { block, runs, bodyMarkers, containingTables } of updates) {
      block.runs = runs; delete block.metadata.html
      if (bodyMarkers) setDocumentNoteBodyMarkers(block, bodyMarkers)
      for (const table of containingTables) delete table.metadata.html
    }
    if (structure) refreshDocumentParagraphRevisionWordCount(candidate)
    else if (updates.length) candidate.wordCount = paragraphs.reduce((sum, pair) => sum + runText(pair.block.runs).replace(/\s/gu, '').length, 0)
    // The candidate already carries exact author/offset decisions. Global or
    // local logging must not re-track the same operations on publication.
    markDocumentRevisionDecision(candidate)
  }
  const insertions = [...changes, ...paragraphChanges].filter(change => change.kind === DocRevisionKind.Insertion).length
  return { changed, insertions, deletions: changes.length + paragraphChanges.length - insertions,
    acceptedExisting: mode === 'compare' ? documentPendingRevisionCount(originalState) : 0 }
}
