import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingRef } from '../../../domain/document-shapes'
import { drawingDescendants, drawingRefKey, indexDrawingState, readDrawingState } from '../../drawing-groups/drawing-group-model'
import type { DocumentLayout, LayoutGlyph } from '../layout/document-layout-types'
import { documentLayoutShapes } from '../layout/document-shape-layout'
import { documentLayoutCharts } from '../layout/document-chart-layout'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { resolveDocumentBlockHost } from '../services/document-block-host'
import { documentDrawingEffectiveProperties, documentDrawingLeafOwners } from '../shapes/document-drawing-state'
import { DocumentPrintError } from './document-print-task'

function invalid(): never {
  throw new DocumentPrintError('DOC_PRINT_INVALID_SELECTION', '请选择同一内容区中的可见绘图或完整组合。')
}

/** Validate roots on the full author model. Linked headers identify their original owner. */
export function documentPrintDrawings(source: DocumentModel, refs: readonly DocumentDrawingRef[], host?: DocumentAuxiliaryBlockHost) {
  if (!Array.isArray(refs) || !refs.length) invalid()
  const sourceHost = host && resolveDocumentBlockHost(source, host).sourceHost
  const owners = documentDrawingLeafOwners(source), properties = documentDrawingEffectiveProperties(source)
  const graph = source.drawingState && indexDrawingState(readDrawingState(source.drawingState))
  const roots = new Set<string>(), visibleLeaves = new Set<string>()
  for (const ref of refs) {
    if (!ref || !['image', 'shape', 'chart', 'group'].includes(ref.kind) || typeof ref.id !== 'string' || !ref.id.trim()) invalid()
    const key = drawingRefKey(ref)
    if (roots.has(key) || graph?.parents.get(key) || properties.get(key)?.visible !== true) invalid()
    roots.add(key)
    const before = visibleLeaves.size
    for (const member of graph ? drawingDescendants(graph, [ref]) : [ref]) {
      if (member.kind === 'group') continue
      const id = drawingRefKey(member), owner = owners.get(id)
      if (!owner || !sameDocumentBlockHost(owner.host, sourceHost)) invalid()
      if (properties.get(id)?.visible) visibleLeaves.add(id)
    }
    if (visibleLeaves.size === before) invalid()
  }
  return {
    // Standalone images already have absolute rectangles. A group only needs its primary glyph.
    glyph(glyph: LayoutGlyph): boolean {
      const group = glyph.imageAtom?.group ?? glyph.shapeAtom?.group ?? glyph.chartAtom?.group
      const key = glyph.shapeAtom ? 'shape:' + glyph.shapeAtom.shapeId : glyph.chartAtom ? 'chart:' + glyph.chartAtom.chartId
        : glyph.imageAtom ? 'image:' + glyph.imageAtom.imageId : undefined
      return group ? roots.has('group:' + group.id) && key === drawingRefKey(group.primaryRef)
        : !!key && !glyph.imageAtom && roots.has(key)
    },
    image(id: string, group?: string): boolean {
      return visibleLeaves.has('image:' + id) && roots.has(group ? 'group:' + group : 'image:' + id)
    },
    assertPlaced(layout: DocumentLayout) {
      const remaining = new Set(visibleLeaves)
      for (const content of [...layout.pageContent, ...layout.auxiliaryContent ?? [], ...layout.noteDecorations ?? []]) {
        for (const image of content.images) remaining.delete('image:' + image.blockId)
      }
      for (const { shape } of documentLayoutShapes(layout)) remaining.delete('shape:' + shape.id)
      for (const { chart } of documentLayoutCharts(layout)) remaining.delete('chart:' + chart.id)
      if (remaining.size) throw new DocumentPrintError('DOC_PRINT_EMPTY_SELECTION', '选中的绘图未完整排入当前打印区域。')
    },
  }
}
