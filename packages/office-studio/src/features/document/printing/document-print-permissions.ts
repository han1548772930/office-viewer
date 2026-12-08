import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutPage } from '../layout/document-layout-types'
import { permissionTargetsForBlock, permissionTargetsForImage, assertDocumentPermission, type DocumentPermissionContext, type DocumentPermissionTarget } from '../permissions/document-permissions'
import { documentNoteDecorationPermissionTargets, documentNotePermissionTargets } from '../permissions/document-note-permissions'
import { documentSectionIds } from '../services/section-header-footer'
import { documentWatermarkRuleTargets, documentWatermarkRulesForPage } from '../watermark/document-watermark'
import { documentLayoutShapes } from '../layout/document-shape-layout'
import { documentLayoutCharts } from '../layout/document-chart-layout'
import { documentShapePermissionTargets } from '../shapes/document-shape-permissions'
import { documentChartPermissionTargets } from '../charts/document-chart-model'
import { documentDrawingEffectiveProperties } from '../shapes/document-drawing-state'
import { indexDrawingState, readDrawingState } from '../../drawing-groups/drawing-group-model'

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
  const properties = documentDrawingEffectiveProperties(model)
  const graph = model.drawingState && indexDrawingState(readDrawingState(model.drawingState))
  const groups = (key: string) => { let id = graph?.parents.get(key); while (id) { add([{ scope: 'entity', id }]); id = graph?.parents.get('group:' + id) } }
  for (const shape of documentLayoutShapes(layout)) if (shape.page === page.index && properties.get('shape:' + shape.shape.id)?.visible !== false) {
    add(documentShapePermissionTargets(model, shape.shape.id))
    groups('shape:' + shape.shape.id)
  }
  for (const chart of documentLayoutCharts(layout)) if (chart.page === page.index && properties.get('chart:' + chart.chart.id)?.visible !== false) {
    add(documentChartPermissionTargets(model, chart.chart.id))
    groups('chart:' + chart.chart.id)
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
  for (const rule of documentWatermarkRulesForPage(model, page, undefined, layout.pages)) add(documentWatermarkRuleTargets(model, rule))
  return [...result.values()]
}
export type DocumentPrintOutputAction = 'print' | 'export'

export function assertDocumentPrintPages(model: DocumentModel, layout: DocumentLayout, pages: readonly LayoutPage[], context: DocumentPermissionContext,
  action: DocumentPrintOutputAction = 'print'): void {
  const rules = model.permissionRules ?? []
  assertDocumentPermission(rules, context, action)
  for (const page of pages) {
    const targets = documentPrintPageTargets(model, layout, page)
    assertDocumentPermission(rules, context, 'view', targets)
  }
}
