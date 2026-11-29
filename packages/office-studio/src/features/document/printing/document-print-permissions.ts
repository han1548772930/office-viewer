import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutPage } from '../layout/document-layout-types'
import { permissionTargetsForBlock, permissionTargetsForImage, assertDocumentPermission, type DocumentPermissionContext, type DocumentPermissionTarget } from '../permissions/document-permissions'
import { documentNoteDecorationPermissionTargets, documentNotePermissionTargets } from '../permissions/document-note-permissions'
import { documentSectionIds } from '../services/section-header-footer'
import { documentWatermarkRuleTargets, documentWatermarkRulesForPage } from '../watermark/document-watermark'

/** Print authorization is independent of export; scoped view grants must also
 * cover the actual body, inherited stories, objects, notes and watermarks. */
export function documentPrintPageTargets(model: DocumentModel, layout: DocumentLayout, page: LayoutPage): DocumentPermissionTarget[] {
  const result = new Map<string, DocumentPermissionTarget>(), ids = documentSectionIds(model)
  const add = (targets: readonly DocumentPermissionTarget[]) => { for (const target of targets) result.set(`${target.scope}:${target.id}`, target) }
  add([...new Set([page.sectionId, ...page.sections.map(section => section.sectionId)])].map(id => ({ scope: 'section', id })))
  const content = layout.pageContent[page.index], auxiliary = [...(layout.auxiliaryContent ?? []), ...(layout.noteDecorations ?? [])].filter(item => item.page === page.index)
  for (const line of [...(content?.lines ?? []), ...auxiliary.flatMap(item => item.lines)]) add(permissionTargetsForBlock(model, line.target.cellBlockId ?? line.target.blockId))
  for (const image of [...(content?.images ?? []), ...auxiliary.flatMap(item => item.images)]) add(permissionTargetsForImage(model, image.blockId))
  for (const cell of [...(content?.cells ?? []), ...auxiliary.flatMap(item => item.cells)]) {
    if (cell.tableId) add(permissionTargetsForBlock(model, cell.tableId))
    if (cell.cellId) add([{ scope: 'entity', id: cell.cellId }])
  }
  const stories = layout.pageHeaderFooters[page.index]
  if (stories && !stories.isParityBlank) for (const story of [stories.headerStory, stories.footerStory]) {
    const index = ids.indexOf(stories.sectionId)
    for (let position = index; position >= 0; position--) {
      const id = ids[position]!, section = model.sectionHeaderFooters?.[id]
      add([{ scope: 'section', id }, { scope: 'entity', id: `${id}:${story}` }])
      if (position === 0 || section && !(section.storyLinkToPrevious?.[story] ?? section.linkToPrevious)) break
    }
  }
  for (const item of layout.auxiliaryContent ?? []) if (item.page === page.index) {
    const host = item.host
    if (host.kind === 'note') add(documentNotePermissionTargets(model, host.noteKind, host.noteId))
    else if (host.kind === 'noteDecoration') add(documentNoteDecorationPermissionTargets(model, host))
    else add([{ scope: 'section', id: item.sourceHost.kind === 'story' ? item.sourceHost.sectionId : host.sectionId }, { scope: 'entity', id: `${host.sectionId}:${host.story}` }])
  }
  for (const rule of documentWatermarkRulesForPage(model, page)) add(documentWatermarkRuleTargets(model, rule))
  return [...result.values()]
}
export function assertDocumentPrintPages(model: DocumentModel, layout: DocumentLayout, pages: readonly LayoutPage[], context: DocumentPermissionContext): void {
  const rules = model.permissionRules ?? []
  assertDocumentPermission(rules, context, 'print')
  for (const page of pages) assertDocumentPermission(rules, context, 'view', documentPrintPageTargets(model, layout, page))
}
