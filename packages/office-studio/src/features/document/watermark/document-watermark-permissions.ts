import type { DocumentModel } from '../../../domain/model'
import type { DocumentWatermarkModel, DocumentWatermarkRule } from '../../../domain/document-watermark'
import type { DocumentPermissionTarget } from '../permissions/document-permissions'
import { documentSectionIds } from '../services/section-header-footer'

export const documentWatermarkEntityId = (id: string) => `watermark:${id}`
export function documentWatermarkRuleTargets(model: DocumentModel, rule: DocumentWatermarkRule): DocumentPermissionTarget[] {
  const sections = rule.scope.kind === 'section' ? [rule.scope.sectionId] : documentSectionIds(model)
  return [{ scope: 'entity', id: documentWatermarkEntityId(rule.id) }, ...sections.flatMap(id => [
    { scope: 'section' as const, id }, { scope: 'entity' as const, id: `${id}:header` },
    { scope: 'entity' as const, id: `${id}:firstPageHeader` }, { scope: 'entity' as const, id: `${id}:evenPageHeader` },
  ])]
}
export function documentWatermarkChangedTargets(model: DocumentModel, next?: DocumentWatermarkModel): DocumentPermissionTarget[] {
  const previous = new Map((model.watermark?.rules ?? []).map(rule => [rule.id, rule])), current = new Map((next?.rules ?? []).map(rule => [rule.id, rule]))
  const result = new Map<string, DocumentPermissionTarget>()
  const previousOrder = new Map([...previous.keys()].map((id, index) => [id, index])), currentOrder = new Map([...current.keys()].map((id, index) => [id, index]))
  for (const id of new Set([...previous.keys(), ...current.keys()])) {
    const before = previous.get(id), after = current.get(id)
    if (previousOrder.get(id) === currentOrder.get(id) && JSON.stringify(before) === JSON.stringify(after)) continue
    for (const rule of [before, after]) if (rule) for (const target of documentWatermarkRuleTargets(model, rule)) result.set(`${target.scope}:${target.id}`, target)
  }
  return [...result.values()]
}
