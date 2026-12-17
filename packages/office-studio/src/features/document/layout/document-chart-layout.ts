import { DocWrapStyle } from '../../../domain/document-kinds'
import type { DocumentDrawingChartDTO } from '../../../domain/document-charts'
import { verticalTableDrawingMatrix } from './document-table-vertical'
import type { DrawingAffineGeometry } from '../../../domain/drawing-affine'
import {drawingAffineBounds,multiplyDrawingAffine} from '../../../domain/drawing-affine'
import {documentChartAtom} from '../charts/document-chart-model'
import type { DocumentLayout,DocumentTextLayoutDisplay,LayoutGlyph,LayoutLine,LayoutRect } from './document-layout-types'
import {documentDrawingInstanceKey,documentLayoutGroupInstances,documentGroupMemberGeometry} from './document-drawing-group-layout'
import type {DocumentShapeLayoutGroup} from './document-shape-layout'
export interface DocumentChartGlyph {chart:DocumentDrawingChartDTO;chartId:string;box:LayoutRect&{left:number;top:number;scale:number};group?:DocumentShapeLayoutGroup;origin?:{dx:number;dy:number}}
export interface DocumentLayoutChart extends LayoutRect {key:string;chart:DocumentDrawingChartDTO;geometry:DrawingAffineGeometry;page:number;line:LayoutLine;glyph:LayoutGlyph;clip?:LayoutRect;host?:LayoutLine['host'];drawingGroupId?:string}
export function documentChartGlyph(run:LayoutGlyph['run'],display:DocumentTextLayoutDisplay|undefined,available:number,maximumHeight:number):DocumentChartGlyph|undefined{
  const atom=documentChartAtom(run);if(!atom)return undefined;const chart=display?.charts?.get(atom.chartId);if(!chart)throw new RangeError('文档图表占位缺少排版作者。')
  const group=display?.drawingGroups?.get('chart:'+chart.id),placement=group?.placement??chart.placement,bounds=drawingAffineBounds(group?.frame??chart.geometry),scale=placement.wrappingStyle===DocWrapStyle.Inline?Math.max(1e-7,Math.min(1,Math.max(1,available)/bounds.width,Math.max(1,maximumHeight)/bounds.height)):1
  return {chartId:chart.id,chart:group?{...chart,placement:{...chart.placement,...placement,anchor:chart.placement.anchor}}:chart,box:{x:0,y:0,left:bounds.left,top:bounds.top,width:bounds.width*scale,height:bounds.height*scale,scale},...(group?{group}:{})}
}
export function documentLayoutCharts(layout:DocumentLayout,
  lines:readonly LayoutLine[]=[...layout.lines,...(layout.auxiliaryContent??[]).flatMap(content=>content.lines),...(layout.noteDecorations??[]).flatMap(content=>content.lines)],
):DocumentLayoutChart[]{const result:DocumentLayoutChart[]=[],seen=new Set<LayoutLine>()
  for(const line of lines){if(seen.has(line))continue;seen.add(line)
    for(const glyph of line.glyphs){
      const atom = glyph.chartAtom
      if (!atom || atom.group || atom.chart.visible === false) continue
      const { scale, left, top, width, height } = atom.box
      const origin = atom.origin ? { x: glyph.x + atom.origin.dx, y: glyph.y + atom.origin.dy } : { x: glyph.x, y: glyph.y }
      const matrix = multiplyDrawingAffine({ a: scale, b: 0, c: 0, d: scale, e: origin.x - left * scale, f: origin.y - top * scale }, atom.chart.geometry.matrix)
      const geometry = { ...atom.chart.geometry, matrix: verticalTableDrawingMatrix(line, origin, width, height, matrix) }
      const bounds = drawingAffineBounds(geometry)
      result.push({key:`chart:${atom.chartId}:${documentDrawingInstanceKey(line, glyph)}`,chart:atom.chart,geometry,x:bounds.left,y:bounds.top,width:bounds.width,height:bounds.height,page:line.page,line,glyph,host:line.host,clip:line.clip})}}
  for(const instance of documentLayoutGroupInstances(layout,lines))for(const chart of instance.group.charts){if(chart.visible===false)continue;const geometry=documentGroupMemberGeometry(instance,chart.geometry),bounds=drawingAffineBounds(geometry);result.push({key:`group-chart:${instance.group.id}:${chart.id}:${documentDrawingInstanceKey(instance.line, instance.glyph)}`,chart:{...chart,placement:{...chart.placement,...instance.group.placement,anchor:chart.placement.anchor}},geometry,x:bounds.left,y:bounds.top,width:bounds.width,height:bounds.height,page:instance.line.page,line:instance.line,glyph:instance.glyph,host:instance.line.host,clip:instance.line.clip,drawingGroupId:instance.group.id})}
  return result}
