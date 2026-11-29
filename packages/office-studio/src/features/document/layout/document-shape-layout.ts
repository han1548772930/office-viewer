import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingShapeDTO,DocumentDrawingRef,DocumentShapePlacement } from '../../../domain/document-shapes'
import type { DrawingAffineGeometry } from '../../../domain/drawing-affine'
import type {DocumentDrawingChartDTO} from '../../../domain/document-charts'
import { drawingAffineBounds, multiplyDrawingAffine } from '../../../domain/drawing-affine'
import { documentShapeAtom, documentShapePlaceholderIndex } from '../shapes/document-shape-anchors'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { drawingDescendants, indexDrawingState, readDrawingState } from '../../drawing-groups/drawing-group-model'
import type { DocumentTextLayoutDisplay, DocumentLayout, LayoutGlyph, LayoutLine, LayoutRect } from './document-layout-types'
import { documentImageObstacle, positionDocumentImage, type DocumentImageObstacle } from './document-image-layout'
import {documentDrawingGroupLayoutContext,documentLayoutGroupInstances,documentGroupMemberGeometry,type DocumentGroupImage} from './document-drawing-group-layout'

export interface DocumentShapeBox extends LayoutRect { scale: number; left: number; top: number }
export interface DocumentShapeLayoutGroup { id: string; primaryId: string;primaryRef:DocumentDrawingRef;frame:DrawingAffineGeometry;placement:DocumentShapePlacement;shapes:DocumentDrawingShapeDTO[];images:DocumentGroupImage[];charts:DocumentDrawingChartDTO[] }
export interface DocumentShapeGlyph {
  shapeId: string; shape: DocumentDrawingShapeDTO; box: DocumentShapeBox
  group?: DocumentShapeLayoutGroup
  /** Relative to the source glyph, so all page/table/story translations apply. */
  origin?: { dx: number; dy: number }
  reference?: { pageDx: number; paragraphDy: number }
}
export interface DocumentLayoutShape extends LayoutRect {
  key: string; shape: DocumentDrawingShapeDTO; geometry: DrawingAffineGeometry; page: number
  host?: LayoutLine['host']; clip?: LayoutRect; line: LayoutLine; glyph: LayoutGlyph; layer: number
  placementOrigin?: { x: number; y: number }
  drawingGroupId?:string
}
export interface DocumentFloatingShape { shapeId: string; rectangle: LayoutRect; pageX: number; paragraphY: number; obstacle?: DocumentImageObstacle }

/** Layout-only maps reference the sole author model; they never enter snapshots. */
export function documentShapeLayoutContext(model: DocumentModel): Pick<DocumentTextLayoutDisplay, 'shapes' | 'shapeGroups'|'drawingGroups'|'charts'> {
  const shapes=new Map((model.shapes??[]).map(shape=>[shape.id,shape])),drawingGroups=documentDrawingGroupLayoutContext(model),shapeGroups=new Map([...drawingGroups].filter(([key])=>key.startsWith('shape:')).map(([key,value])=>[key.slice(6),value]))
  return {shapes,shapeGroups,drawingGroups,charts:new Map((model.charts??[]).map(chart=>[chart.id,chart]))}
}
export function documentShapeBox(shape: DocumentDrawingShapeDTO, available: number, maximumHeight: number, group?: DocumentShapeLayoutGroup): DocumentShapeBox {
  const bounds = drawingAffineBounds(group?.frame ?? shape.geometry)
  const scale = (group?.placement??shape.placement).wrappingStyle === 'inline' ? Math.max(1e-7, Math.min(1, Math.max(1, available) / Math.max(1e-7, bounds.width), Math.max(1, maximumHeight) / Math.max(1e-7, bounds.height))) : 1
  return { x: 0, y: 0, width: bounds.width * scale, height: bounds.height * scale, scale, left: bounds.left, top: bounds.top }
}
export function documentShapeGlyph(run: LayoutGlyph['run'], display: Pick<DocumentTextLayoutDisplay, 'shapes' | 'shapeGroups'> | undefined,
  available: number, maximumHeight: number): DocumentShapeGlyph | undefined {
  const atom = documentShapeAtom(run)
  if (!atom) return undefined
  const shape = display?.shapes?.get(atom.shapeId)
  if (!shape) throw new RangeError('形状占位没有对应的排版作者。')
  const group = display?.shapeGroups?.get(shape.id)
  return { shapeId: shape.id, shape, box: documentShapeBox(shape, available, maximumHeight, group), ...(group ? { group } : {}) }
}
export function documentShapeInlinePrimary(atom: DocumentShapeGlyph): boolean {
  return (atom.group?.placement??atom.shape.placement).wrappingStyle === 'inline' && (!atom.group || atom.group.primaryRef.kind==='shape'&&atom.group.primaryId === atom.shapeId)
}
export function positionDocumentFloatingShape(atom: DocumentShapeGlyph, page: Parameters<typeof positionDocumentImage>[1], column: Parameters<typeof positionDocumentImage>[2], paragraphY: number): DocumentFloatingShape {
  const placement=atom.group?.placement??atom.shape.placement,rectangle = { ...positionDocumentImage(placement, page, column, paragraphY, atom.box), width: atom.box.width, height: atom.box.height }
  return { shapeId: atom.shapeId, rectangle, pageX: page.x, paragraphY, ...(!atom.group || atom.group.primaryRef.kind==='shape'&&atom.group.primaryId === atom.shapeId ? { obstacle: documentImageObstacle(rectangle,placement) } : {}) }
}
export function bindDocumentFloatingShapeOrigins(line: LayoutLine, floating: readonly DocumentFloatingShape[]): void {
  for (const glyph of line.glyphs) {
    if(glyph.imageAtom?.group){const placed=floating.find(item=>item.shapeId==='image:'+glyph.imageAtom!.imageId);if(placed)glyph.imageAtom={...glyph.imageAtom,origin:{dx:placed.rectangle.x-glyph.x,dy:placed.rectangle.y-glyph.y}}}
    if(glyph.chartAtom){const placed=floating.find(item=>item.shapeId==='chart:'+glyph.chartAtom!.chartId);if(placed)glyph.chartAtom={...glyph.chartAtom,origin:{dx:placed.rectangle.x-glyph.x,dy:placed.rectangle.y-glyph.y}}}
    const atom = glyph.shapeAtom
    if (!atom) continue
    const placed = floating.find(item => item.shapeId === atom.shapeId)
    if (placed) glyph.shapeAtom = { ...atom, origin: { dx: placed.rectangle.x - glyph.x, dy: placed.rectangle.y - glyph.y },
      reference: { pageDx: placed.pageX - glyph.x, paragraphDy: placed.paragraphY - glyph.y } }
  }
}

/** Actual glyph positions are authoritative after pagination, columns, tables,
 * repeated headers, linked stories and note fragments have been translated. */
export function documentLayoutShapes(layout: DocumentLayout): DocumentLayoutShape[] {
  const lines = [...layout.lines, ...(layout.auxiliaryContent ?? []).flatMap(content => content.lines), ...(layout.noteDecorations ?? []).flatMap(content => content.lines)]
  const seen = new Set<LayoutLine>(), output: DocumentLayoutShape[] = [], primary = new Map<string, { x: number; y: number }>()
  const key = (line: LayoutLine, atom: DocumentShapeGlyph) => `${line.page}:${line.sectionFragment ?? ''}:${line.column ?? ''}:${line.tableCellId ?? ''}:${!!line.repeatedHeader}:${atom.group?.id ?? atom.shapeId}`
  for (const line of lines) for (const glyph of line.glyphs) if (glyph.shapeAtom && documentShapeInlinePrimary(glyph.shapeAtom)) primary.set(key(line, glyph.shapeAtom), { x: glyph.x, y: glyph.y })
  for (const line of lines) {
    if (seen.has(line)) continue
    seen.add(line)
    for (const glyph of line.glyphs) {
      const atom = glyph.shapeAtom
      if (!atom || atom.group || atom.shape.visible === false) continue
      const origin = atom.origin ? { x: glyph.x + atom.origin.dx, y: glyph.y + atom.origin.dy } : atom.group ? primary.get(key(line, atom)) : { x: glyph.x, y: glyph.y }
      if (!origin) continue
      const matrix = multiplyDrawingAffine({ a: atom.box.scale, b: 0, c: 0, d: atom.box.scale,
        e: origin.x - atom.box.left * atom.box.scale, f: origin.y - atom.box.top * atom.box.scale }, atom.shape.geometry.matrix)
      const geometry = { ...atom.shape.geometry, matrix }, bounds = drawingAffineBounds(geometry)
      output.push({ key: `${key(line, atom)}:${atom.shapeId}:${glyph.offset}`, shape: atom.shape, geometry,
        x: bounds.left, y: bounds.top, width: bounds.width, height: bounds.height, page: line.page, host: line.host, clip: line.clip,
        line, glyph, layer: atom.shape.placement.layer ?? 0,
        ...(atom.reference ? { placementOrigin: { x: glyph.x + atom.reference.pageDx, y: glyph.y + atom.reference.paragraphDy } } : {}) })
    }
  }
  for(const instance of documentLayoutGroupInstances(layout))for(const shape of instance.group.shapes){if(shape.visible===false)continue;const geometry=documentGroupMemberGeometry(instance,shape.geometry),bounds=drawingAffineBounds(geometry),{line,glyph}=instance
    output.push({key:`group:${instance.group.id}:${line.page}:${shape.id}:${glyph.offset}`,shape:{...shape,placement:{...shape.placement,...instance.group.placement,anchor:shape.placement.anchor}},geometry,x:bounds.left,y:bounds.top,width:bounds.width,height:bounds.height,page:line.page,host:line.host,clip:line.clip,line,glyph,layer:shape.placement.layer??0,drawingGroupId:instance.group.id})}
  return output
}
