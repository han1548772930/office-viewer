import type { DocumentModel } from '../../../domain/model'
import type { DocumentWatermarkModel, DocumentWatermarkRule } from '../../../domain/document-watermark'
import { documentSectionIds, resolveSectionHeaderFooter } from '../services/section-header-footer'
import { assertDocumentPermission, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentWatermarkSections, normalizeDocumentWatermark } from './document-watermark-model'
import { documentWatermarkChangedTargets, documentWatermarkRuleTargets } from './document-watermark-permissions'
import { documentPageStorySectionId, documentPageStorySectionPageIndex } from '../layout/document-page-story-owner'
import type { LayoutPage } from '../layout/document-layout-types'
import { assertDocumentWatermarkPlacementSourcesBudget, bindDocumentWatermarkPlacementSource, reconcileDocumentWatermarkPlacementSources } from './document-watermark-placement'
import { documentBookmarkMetadata, setDocumentBookmarks } from '../model/document-bookmark-anchors'
import { cloneModel } from '../../../domain/serialization'
export { documentWatermarkChangedTargets, documentWatermarkRuleTargets, documentWatermarkEntityId } from './document-watermark-permissions'

export const DOCUMENT_WATERMARK_COMMAND = 'doc.command.set-document-watermarks'
export const DOCUMENT_WATERMARK_EDITOR_OPERATION = 'doc.operation.edit-document-watermarks'
export interface DocumentWatermarkCommand { id: typeof DOCUMENT_WATERMARK_COMMAND; watermark: DocumentWatermarkModel | null }
export function documentWatermarkCommandState(model: DocumentModel, context: DocumentPermissionContext, next?: DocumentWatermarkModel) {
  return resolveDocumentPermission(model.permissionRules ?? [], context, 'edit', next === undefined
    ? (model.watermark?.rules ?? []).flatMap(rule => documentWatermarkRuleTargets(model, rule)) : documentWatermarkChangedTargets(model, next))
}
export function setDocumentWatermarks(model: DocumentModel, value: DocumentWatermarkModel | null, context: DocumentPermissionContext): void {
  const normalized = value === null ? undefined : normalizeDocumentWatermark(value), next = normalized?.rules.length ? normalized : undefined
  if (next) assertDocumentWatermarkSections(next, documentSectionIds(model))
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', documentWatermarkChangedTargets(model, next))
  // Bookmark projection can migrate header content and update note metadata.
  // Publish those owned fields only after all source bindings are valid.
  const candidate: DocumentModel = { ...model, ...cloneModel({ metadata: model.metadata, sectionHeaderFooters: model.sectionHeaderFooters,
    footnotes: model.footnotes, endnotes: model.endnotes, noteSettings: model.noteSettings }) }
  const previous = new Map(model.watermark?.rules.map(rule => [rule.id, rule]) ?? [])
  const rebound = new Set(next?.rules.filter(rule => JSON.stringify(previous.get(rule.id)?.placement?.source) !== JSON.stringify(rule.placement?.source)
    || JSON.stringify(previous.get(rule.id)?.scope) !== JSON.stringify(rule.scope) || JSON.stringify(previous.get(rule.id)?.headerStories) !== JSON.stringify(rule.headerStories)).map(rule => rule.id) ?? [])
  const bookmarks = documentBookmarkMetadata(model.metadata), retained = bookmarks.filter(bookmark =>
    typeof bookmark.metadata?.officeWatermarkPlacementRuleId !== 'string' || !rebound.has(bookmark.metadata.officeWatermarkPlacementRuleId))
  if (retained.length !== bookmarks.length) setDocumentBookmarks(candidate, retained)
  if (next) candidate.watermark = next
  else delete candidate.watermark
  assertDocumentWatermarkPlacementSourcesBudget(candidate)
  for (const rule of next?.rules ?? []) bindDocumentWatermarkPlacementSource(candidate, rule)
  reconcileDocumentWatermarkPlacementSources(candidate)
  if (candidate.watermark) model.watermark = candidate.watermark
  else delete model.watermark
  model.metadata = candidate.metadata; model.sectionHeaderFooters = candidate.sectionHeaderFooters
  model.footnotes = candidate.footnotes; model.endnotes = candidate.endnotes; model.noteSettings = candidate.noteSettings
}
/** Removing a section break merges its range into the nearest preceding
 * surviving section. Keep all authored objects, IDs and stack order; the
 * enclosing candidate transaction validates both source and destination ACLs. */
export function reconcileDocumentWatermarkSections(before: DocumentModel, after: DocumentModel): void {
  if (!after.watermark) return
  const previous = documentSectionIds(before), surviving = new Set(documentSectionIds(after))
  const destinations = new Map<string, string>()
  let destination = 'first'
  for (const id of previous) {
    if (surviving.has(id)) destination = id
    else destinations.set(id, destination)
  }
  for (const rule of after.watermark.rules) if (rule.scope.kind === 'section') {
    const next = destinations.get(rule.scope.sectionId)
    if (next) rule.scope = { kind: 'section', sectionId: next }
  }
  assertDocumentWatermarkSections(after.watermark, [...surviving])
}
export function documentWatermarkRulesForPage(model: DocumentModel, page: Pick<LayoutPage, 'index' | 'sectionId'> & Partial<Pick<LayoutPage, 'sections' | 'sectionPageIndex' | 'pageNumber' | 'isParityBlank'>>,
  context?: DocumentPermissionContext, pages?: readonly LayoutPage[]): DocumentWatermarkRule[] {
  const sectionId = documentPageStorySectionId(page)
  const section = resolveSectionHeaderFooter(model, sectionId)
  const sectionPage = pages ? documentPageStorySectionPageIndex(page, pages) : sectionId === page.sectionId ? page.sectionPageIndex ?? 0 : 0
  const story = section.differentFirstPage && sectionPage === 0 ? 'firstPageHeader'
    : section.differentOddEven && (page.pageNumber ?? page.index + 1) % 2 === 0 ? 'evenPageHeader' : 'header'
  return (model.watermark?.rules ?? []).filter(rule => {
    const scope = rule.scope, matches = scope.kind === 'document' || scope.kind === 'section' && scope.sectionId === sectionId
      || scope.kind === 'pages' && page.index + 1 >= scope.startPage && page.index + 1 <= scope.endPage
    return matches && (!rule.headerStories || !page.isParityBlank && rule.headerStories.includes(story))
      && (!context || resolveDocumentPermission(model.permissionRules ?? [], context, 'view', documentWatermarkRuleTargets(model, rule)).allowed)
  })
}
