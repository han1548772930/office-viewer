import { DOCUMENT_NOTE_KINDS, DocHostKind, DocNoteKind, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentModel, DocumentSectionHeaderFooter } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentBlockHostId, documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentRevisionState, documentRevisionTargets, documentRevisionTargetBlock, markDocumentRevisionDecision,
  setDocumentRevisionState, type DocumentRevisionState } from '../model/document-revisions'
import { DOCUMENT_STORY_KEYS } from '../model/document-story'
import { documentDormantNoteDecorationHost, documentDormantNoteDecorations, DOCUMENT_NOTE_DECORATION_HOST_KEYS, setDocumentNoteDecorationContent } from '../model/document-note-decoration-host'
import type { DocumentPermissionContext } from '../permissions/document-permissions'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost, resolveDocumentStoredBlockHost } from './document-block-host'
import { documentSectionIds } from './section-header-footer'
import { documentComparisonPageProperties } from './document-review-comparison-properties'
import type { DocumentComparisonMode, DocumentComparisonOptions, DocumentComparisonResult } from './document-review-comparison'
import { assertDocumentComparisonNotePairs, compareDocumentNoteInsertions, documentComparisonNoteHostKey, documentComparisonNoteReferences, registerDocumentComparisonNoteScope } from './document-review-comparison-notes'
import { compareDocumentBodyMarkerRevisions } from './document-review-comparison-markers'

type CompareScope = (candidate: DocumentModel, revised: DocumentModel, mode: DocumentComparisonMode, options: DocumentComparisonOptions,
  permission: DocumentPermissionContext, now: string) => DocumentComparisonResult
interface Limits { paragraphs: number; textUnits: number; operations: number }

/** Use each actual stored owner, including dormant linked content. A legacy
 * literal is migrated on the detached candidate before selecting scopes. */
function prepareStories(model: DocumentModel): DocumentModel {
  const prepared = cloneModel(model)
  for (const [sectionId, section] of Object.entries(prepared.sectionHeaderFooters ?? {})) for (const story of DOCUMENT_STORY_KEYS) {
    if (section.storyContent?.[story]?.blocks !== undefined) continue
    if (!section.storyContent?.[story] && !section[story] && !section.pageFields?.some(field => field.story === story)) continue
    const content = resolveDocumentStoredBlockHost(prepared, { kind: 'story', sectionId, story }).content
    section.storyContent = { ...section.storyContent, [story]: content }
  }
  for (const noteKind of DOCUMENT_NOTE_KINDS) {
    for (const [noteId, note] of Object.entries((noteKind === DocNoteKind.Footnote ? prepared.footnotes : prepared.endnotes) ?? {})) {
      if (note.content?.blocks !== undefined) continue
      note.content = resolveDocumentStoredBlockHost(prepared, { kind: 'note', noteKind, noteId }).content
    }
    for (const decoration of DOCUMENT_NOTE_DECORATION_HOST_KEYS) {
      const content = prepared.noteSettings?.[noteKind]?.[decoration]
      if (!content || content.blocks !== undefined) continue
      const host = { kind: 'noteDecoration' as const, noteKind, decoration }
      setDocumentNoteDecorationContent(prepared, host, resolveDocumentStoredBlockHost(prepared, host).content)
    }
    for (const [index, content] of documentDormantNoteDecorations(prepared, noteKind).entries()) {
      if (content.blocks !== undefined) continue
      const host = documentDormantNoteDecorationHost(prepared, noteKind, index)
      setDocumentNoteDecorationContent(prepared, host, resolveDocumentStoredBlockHost(prepared, host).content)
    }
  }
  return prepared
}

function hostKey(host: DocumentAuxiliaryBlockHost, sections: readonly string[]): string {
  if (host.kind === DocHostKind.Story) {
    const section = sections.indexOf(host.sectionId)
    if (section < 0) throw new RangeError('比较内容区的节已失效。')
    return JSON.stringify(['story', section, host.story])
  }
  return documentBlockHostId(host)
}

function headerFooterTopology(model: DocumentModel, sections: readonly string[]): unknown[] {
  return sections.map(id => {
    const source: Partial<DocumentSectionHeaderFooter> = model.sectionHeaderFooters?.[id] ?? {}
    const { storyContent: _content, pageFields, ...properties } = source
    for (const story of DOCUMENT_STORY_KEYS) delete properties[story]
    // Resolved literal caches are derived from the block tree. Page fields and
    // link/different-page flags still belong to the document and must agree.
    return { ...properties, pageFields: pageFields ?? [] }
  })
}

function scopedRevisionState(model: DocumentModel, state: DocumentRevisionState): DocumentRevisionState {
  const targets = documentRevisionTargets(model)
  return { ...state, notes: undefined, bodyMarkers: undefined, changes: state.changes.filter(change => targets.has(change.blockId)),
    paragraphFormats: state.paragraphFormats?.filter(change => targets.has(change.blockId)),
    paragraphs: state.paragraphs?.filter(change => targets.has(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)) }
}

function comparisonScope(model: DocumentModel, state: DocumentRevisionState, host?: DocumentAuxiliaryBlockHost): DocumentModel {
  const scoped = host ? documentModelForStoredBlockHost(model, host) : { ...model, metadata: { ...model.metadata },
    sectionHeaderFooters: undefined, footnotes: undefined, endnotes: undefined, noteSettings: undefined }
  const scopedState = scopedRevisionState(scoped, state)
  setDocumentRevisionState(scoped, scopedState)
  return scoped
}

/** ONLYOFFICE sdkjs word/sdk-all.js (99dbe255), ComparisonOptions near 12918
 * and A.prototype.igj: headers/footers and matched note owners are compared as
 * separate document contents. Keep one global revision state and one history
 * transaction; never feed auxiliary paragraph IDs through body coordinates. */
export function applyDocumentComparisonHosts(candidate: DocumentModel, revised: DocumentModel, mode: DocumentComparisonMode,
  options: DocumentComparisonOptions, permission: DocumentPermissionContext, now: string, limits: Limits, compareScope: CompareScope): DocumentComparisonResult {
  const prepared = prepareStories(candidate), sourceDocument = prepareStories(revised)
  const originals = documentStoredBlockHosts(prepared), incoming = documentStoredBlockHosts(sourceDocument)
  const leftSections = documentSectionIds(prepared), rightSections = documentSectionIds(sourceDocument)
  if (leftSections.length !== rightSections.length || !equivalentModelData(headerFooterTopology(prepared, leftSections), headerFooterTopology(sourceDocument, rightSections))
    || !equivalentModelData(documentComparisonPageProperties(prepared), documentComparisonPageProperties(sourceDocument))) {
    throw new Error('文档的页面、节或故事区所有权不同，尚不能保真比较或合并。')
  }
  const leftNotes = documentComparisonNoteReferences(prepared, host => hostKey(host, leftSections)), rightNotes = documentComparisonNoteReferences(sourceDocument, host => hostKey(host, rightSections))
  assertDocumentComparisonNotePairs(leftNotes, rightNotes)
  const originalKey = (host: DocumentAuxiliaryBlockHost) => documentComparisonNoteHostKey(host, leftNotes, value => hostKey(value, leftSections))
  const revisedKey = (host: DocumentAuxiliaryBlockHost) => documentComparisonNoteHostKey(host, rightNotes, value => hostKey(value, rightSections))
  const incomingByKey = new Map(incoming.map(entry => [revisedKey(entry.host), entry]))
  if (originals.length !== incomingByKey.size || originals.some(entry => !incomingByKey.has(originalKey(entry.host)))) {
    throw new Error('文档故事区的结构不同，尚不能保存故事区增删修订。')
  }
  const originalState = documentRevisionState(prepared), revisedState = documentRevisionState(sourceDocument)
  const markerBefore = originalState.bodyMarkers?.length || revisedState.bodyMarkers?.length ? cloneModel(prepared) : undefined
  if (mode === 'compare' && originalState.bodyMarkers?.length && options.acceptExistingChanges !== true) throw new Error('比较前需要确认接受原稿中已有的正文标记修订。')
  if (mode === 'compare' && originalState.notes?.length && options.acceptExistingChanges !== true) {
    throw new Error('比较前需要确认接受原稿中已有的注释插入修订。')
  }
  const notes = compareDocumentNoteInsertions(prepared, sourceDocument, originalState.notes ?? [], revisedState.notes ?? [],
    leftNotes, rightNotes, mode === 'combine', permission)
  const notesChanged = !equivalentModelData(originalState.notes ?? [], notes)
  let units = 0
  for (const [model, state] of [[prepared, originalState], [sourceDocument, revisedState]] as const) {
    const targets = documentRevisionTargets(model)
    if (targets.size > limits.paragraphs) throw new RangeError('文档比较超过段落预算。')
    for (const target of targets.values()) for (const run of documentRevisionTargetBlock(model, target)?.runs ?? []) units += run.text.length
    for (const change of state.changes) {
      if (!targets.has(change.blockId)) throw new Error('待处理修订无法定位。')
      if (change.kind === DocRevisionKind.Deletion) for (const run of change.runs) units += run.text.length
    }
    for (const change of state.paragraphs ?? []) if (change.kind === DocRevisionKind.Deletion) for (const run of change.block.runs) units += run.text.length
    if (units > limits.textUnits) throw new RangeError('文档正文超出比较预算。')
  }
  // A later host can reject a permission/range/format mismatch. Prepare all
  // scopes on one detached candidate before publishing any visible changes.
  const changes: DocumentRevisionState['changes'] = [], paragraphs: NonNullable<DocumentRevisionState['paragraphs']> = []
  const body = comparisonScope(prepared, originalState), sourceBody = comparisonScope(sourceDocument, revisedState)
  registerDocumentComparisonNoteScope(body, leftNotes); registerDocumentComparisonNoteScope(sourceBody, rightNotes)
  const result = compareScope(body, sourceBody, mode, options, permission, now)
  prepared.blocks = body.blocks
  const bodyState = documentRevisionState(body)
  changes.push(...bodyState.changes)
  paragraphs.push(...bodyState.paragraphs ?? [])
  for (const entry of originals) {
    const other = incomingByKey.get(originalKey(entry.host))!
    const target = comparisonScope(prepared, originalState, entry.host), source = comparisonScope(sourceDocument, revisedState, other.host)
    registerDocumentComparisonNoteScope(target, leftNotes); registerDocumentComparisonNoteScope(source, rightNotes)
    const output = compareScope(target, source, mode, options, permission, now), state = documentRevisionState(target)
    changes.push(...state.changes)
    paragraphs.push(...state.paragraphs ?? [])
    if (changes.length + paragraphs.length + notes.length > limits.operations) throw new RangeError('生成的修订超出比较预算。')
    if (output.changed) applyDocumentBlockHostModel(prepared, entry.host, target, { stored: true })
    result.changed ||= output.changed
    result.insertions += output.insertions; result.deletions += output.deletions; result.acceptedExisting += output.acceptedExisting
  }
  result.changed ||= notesChanged
  const bodyMarkers = markerBefore ? compareDocumentBodyMarkerRevisions(markerBefore, prepared, sourceDocument,
    originalState.bodyMarkers ?? [], revisedState.bodyMarkers ?? [], leftNotes, rightNotes, mode === 'combine', permission) : []
  if (changes.length + paragraphs.length + notes.length + bodyMarkers.length > limits.operations) throw new RangeError('生成的修订超出比较预算。')
  result.changed ||= !equivalentModelData(originalState.bodyMarkers ?? [], bodyMarkers)
  result.insertions += bodyMarkers.filter(change => change.kind === DocRevisionKind.Insertion).length
  result.deletions += bodyMarkers.filter(change => change.kind === DocRevisionKind.Deletion).length
  result.insertions += notes.length
  if (mode === 'compare') result.acceptedExisting += originalState.notes?.length ?? 0
  if (mode === 'compare') result.acceptedExisting += originalState.bodyMarkers?.length ?? 0
  if (result.changed) {
    prepared.wordCount = body.wordCount
    setDocumentRevisionState(prepared, { ...originalState, changes, paragraphs: paragraphs.length ? paragraphs : undefined, notes: notes.length ? notes : undefined,
      bodyMarkers: bodyMarkers.length ? bodyMarkers : undefined })
    Object.assign(candidate, prepared)
    markDocumentRevisionDecision(candidate)
  }
  return result
}
