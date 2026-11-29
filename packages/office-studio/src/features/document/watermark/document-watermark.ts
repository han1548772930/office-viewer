import type { DocumentModel } from '../../../domain/model'
import type { DocumentWatermarkModel, DocumentWatermarkRule } from '../../../domain/document-watermark'
import { documentSectionIds } from '../services/section-header-footer'
import { assertDocumentPermission, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentWatermarkSections, normalizeDocumentWatermark } from './document-watermark-model'
import { documentWatermarkChangedTargets, documentWatermarkRuleTargets } from './document-watermark-permissions'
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
  if (next) model.watermark = next
  else delete model.watermark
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
export function documentWatermarkRulesForPage(model: DocumentModel, page: { index: number; sectionId: string; sections?: Array<{ sectionId: string }> },
  context?: DocumentPermissionContext): DocumentWatermarkRule[] {
  const sections = new Set([page.sectionId, ...(page.sections ?? []).map(section => section.sectionId)])
  return (model.watermark?.rules ?? []).filter(rule => {
    const scope = rule.scope, matches = scope.kind === 'document' || scope.kind === 'section' && sections.has(scope.sectionId)
      || scope.kind === 'pages' && page.index + 1 >= scope.startPage && page.index + 1 <= scope.endPage
    return matches && (!context || resolveDocumentPermission(model.permissionRules ?? [], context, 'view', documentWatermarkRuleTargets(model, rule)).allowed)
  })
}
