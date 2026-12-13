import type { DrawCommand, RenderRect, TextCommand } from '../../../rendering/contracts'
import { drawingAffinePoint, invertDrawingAffine, type DrawingAffineMatrix } from '../../../domain/drawing-affine'
import { measureCanvasTextBounds } from '../../../rendering/spreadsheet/text-metrics'
import { chartColorChannels } from '../../charts/chart-color'
import type { ChartContentTooltip } from '../../charts/chart-content-tooltip'
import type { ChartVector } from '../../charts/chart-geometry'

interface SectorHit { kind: 'sector'; center: ChartVector; inner: number; outer: number; start: number; end: number; clip?: RenderRect }
export type DocumentChartHitShape = DrawCommand | SectorHit
export interface DocumentChartContentHit { content: ChartContentTooltip; bounds: RenderRect; shape: DocumentChartHitShape }
interface Target { shape: DocumentChartHitShape; bounds: RenderRect; text?: RenderRect; inverse?: DrawingAffineMatrix; content: (point: ChartVector) => ChartContentTooltip | undefined }
const ROWS = 64

/** Index the commands of the accepted Canvas frame, including their actual
 * polygons, line widths, text metrics, transforms and clips. Row buckets bound
 * repeated pointer queries; no source records or chart layout run on hover. */
export class DocumentChartHitIndex {
  private readonly targets: Target[] = []
  private readonly rows = Array.from({ length: ROWS }, () => [] as number[])
  private readonly spanning: number[] = []
  private links = 0
  private targetBytes = 0
  private readonly frame: RenderRect
  constructor(frame: RenderRect) { this.frame = frame }
  add(shape: DocumentChartHitShape, content: Target['content']): void {
    if (!validFrame(this.frame) || !visible(shape)) return
    let inverse: DrawingAffineMatrix | undefined
    try { if ('matrix' in shape && shape.matrix) inverse = invertDrawingAffine(shape.matrix) } catch { return }
    const text = shape.kind === 'text' ? textRect(shape) : undefined, bounds = boundsOf(shape, text)
    if (text && (!text.width || !text.height)) return
    if (!bounds || ![bounds.x,bounds.y,bounds.width,bounds.height].every(Number.isFinite)) return
    const top = Math.max(bounds.y,this.frame.y), bottom = Math.min(bounds.y+bounds.height,this.frame.y+this.frame.height)
    if (bottom < top || bounds.x+bounds.width < this.frame.x || bounds.x > this.frame.x+this.frame.width) return
    const index = this.targets.length, first = this.row(top), last = this.row(bottom)
    this.targets.push({shape,bounds,text,inverse,content})
    // Admission allowances for targets, cached metrics/inverses and providers;
    // these are conservative object estimates, not measured heap usage.
    this.targetBytes += 288 + (text ? 64 : 0) + (inverse ? 96 : 0)
    if (last-first > 16) { this.spanning.push(index);this.links++ }
    else for(let row=first;row<=last;row++){this.rows[row]!.push(index);this.links++}
  }
  hit(point: ChartVector): DocumentChartContentHit | undefined {
    if (!validFrame(this.frame) || ![point.x,point.y].every(Number.isFinite) || !inside(this.frame,point)) return
    const row=this.rows[this.row(point.y)]!,large=this.spanning
    let a=row.length-1,b=large.length-1
    while(a>=0||b>=0){
      const index=a>=0&&(b<0||row[a]!>large[b]!)?row[a--]!:large[b--]!,target=this.targets[index]!
      if(!inside(target.bounds,point)||!touches(target,point))continue
      const content=target.content(point)
      if(content)return {content,bounds:target.bounds,shape:target.shape}
    }
  }
  get estimatedBytes():number{return this.targetBytes+this.links*8+ROWS*32}
  private row(y:number):number{return Math.min(ROWS-1,Math.max(0,Math.floor((y-this.frame.y)/Math.max(1,this.frame.height)*ROWS)))}
}

function validFrame(frame:RenderRect):boolean{return [frame.x,frame.y,frame.width,frame.height].every(Number.isFinite)&&frame.width>0&&frame.height>0}
function inside(rect:RenderRect,point:ChartVector):boolean{return point.x>=rect.x&&point.y>=rect.y&&point.x<=rect.x+rect.width&&point.y<=rect.y+rect.height}
function alpha(color:string):boolean{return chartColorChannels(color)[3]>0}
function visible(shape:DocumentChartHitShape):boolean{
  if(shape.kind==='sector')return shape.outer>shape.inner&&shape.end>shape.start
  if(shape.kind==='rect')return alpha(shape.fill)||!!shape.stroke&&(shape.strokeWidth??1)>0&&alpha(shape.stroke)
  if(shape.kind==='polygon')return alpha(shape.fill)
  if(shape.kind==='line')return (shape.width??1)>0&&alpha(shape.color)
  if(shape.kind==='text')return !!shape.text&&alpha(shape.color)
  return false
}
function textRect(command:TextCommand):RenderRect{
  return measureCanvasTextBounds(command)
}
function localBounds(shape:DocumentChartHitShape,text?:RenderRect):RenderRect|undefined{
  if(shape.kind==='sector')return {x:shape.center.x-shape.outer,y:shape.center.y-shape.outer,width:shape.outer*2,height:shape.outer*2}
  if(shape.kind==='text'){
    const box=text!,angle=(shape.rotation??0)*Math.PI/180
    if(!angle)return box
    return pointsBounds(corners(box).map(point=>rotate(point,shape,-angle)))
  }
  if(shape.kind==='polygon')return pointsBounds(shape.points)
  if(shape.kind==='line'){const half=(shape.width??1)/2+2;return {x:Math.min(shape.x1,shape.x2)-half,y:Math.min(shape.y1,shape.y2)-half,width:Math.abs(shape.x2-shape.x1)+half*2,height:Math.abs(shape.y2-shape.y1)+half*2}}
  if(shape.kind==='rect'){const half=(shape.strokeWidth??1)/2;return {x:shape.x-half,y:shape.y-half,width:shape.width+half*2,height:shape.height+half*2}}
}
function boundsOf(shape:DocumentChartHitShape,text?:RenderRect):RenderRect|undefined{
  let box=localBounds(shape,text);if(!box)return
  if('matrix' in shape&&shape.matrix)box=pointsBounds(corners(box).map(point=>drawingAffinePoint(shape.matrix!,point.x,point.y)))
  if(box&&shape.clip){const left=Math.max(box.x,shape.clip.x),top=Math.max(box.y,shape.clip.y),right=Math.min(box.x+box.width,shape.clip.x+shape.clip.width),bottom=Math.min(box.y+box.height,shape.clip.y+shape.clip.height);if(right<left||bottom<top)return;box={x:left,y:top,width:right-left,height:bottom-top}}
  return box
}
function touches(target:Target,world:ChartVector):boolean{
  const {shape}=target
  if(shape.clip&&!inside(shape.clip,world))return false
  const point=target.inverse?drawingAffinePoint(target.inverse,world.x,world.y):world
  if('localClip' in shape&&shape.localClip&&!inside(shape.localClip,point))return false
  if(shape.kind==='sector'){
    const dx=point.x-shape.center.x,dy=point.y-shape.center.y,radius=Math.hypot(dx,dy),circle=Math.PI*2,span=Math.min(circle,shape.end-shape.start),angle=((Math.atan2(dy,dx)-shape.start)%circle+circle)%circle
    return radius>=shape.inner&&radius<=shape.outer&&(span>=circle-1e-10||angle<=span+1e-10)
  }
  if(shape.kind==='text')return inside(target.text!,rotate(point,shape,(shape.rotation??0)*Math.PI/180))
  if(shape.kind==='polygon')return inPolygon(shape.points,point)
  if(shape.kind==='line')return segmentDistance(point,{x:shape.x1,y:shape.y1},{x:shape.x2,y:shape.y2})<=(shape.width??1)/2+2
  if(shape.kind==='rect'){
    if(alpha(shape.fill)&&inside(shape,point))return true
    const half=(shape.strokeWidth??1)/2
    return !!shape.stroke&&alpha(shape.stroke)&&inside({x:shape.x-half,y:shape.y-half,width:shape.width+half*2,height:shape.height+half*2},point)
      &&!inside({x:shape.x+half,y:shape.y+half,width:Math.max(0,shape.width-half*2),height:Math.max(0,shape.height-half*2)},point)
  }
  return false
}
function rotate(point:ChartVector,origin:ChartVector,radians:number):ChartVector{const dx=point.x-origin.x,dy=point.y-origin.y,c=Math.cos(radians),s=Math.sin(radians);return {x:origin.x+dx*c+dy*s,y:origin.y-dx*s+dy*c}}
function corners(box:RenderRect):ChartVector[]{return [{x:box.x,y:box.y},{x:box.x+box.width,y:box.y},{x:box.x+box.width,y:box.y+box.height},{x:box.x,y:box.y+box.height}]}
function pointsBounds(points:readonly ChartVector[]):RenderRect|undefined{if(!points.length)return;let left=Infinity,top=Infinity,right=-Infinity,bottom=-Infinity;for(const point of points){left=Math.min(left,point.x);top=Math.min(top,point.y);right=Math.max(right,point.x);bottom=Math.max(bottom,point.y)}return {x:left,y:top,width:right-left,height:bottom-top}}
function segmentDistance(point:ChartVector,a:ChartVector,b:ChartVector):number{const dx=b.x-a.x,dy=b.y-a.y,t=Math.max(0,Math.min(1,((point.x-a.x)*dx+(point.y-a.y)*dy)/(dx*dx+dy*dy||1)));return Math.hypot(point.x-a.x-dx*t,point.y-a.y-dy*t)}
function inPolygon(points:readonly ChartVector[],point:ChartVector):boolean{let result=false;for(let i=0,j=points.length-1;i<points.length;j=i++){const a=points[j]!,b=points[i]!;if(segmentDistance(point,a,b)<1e-7)return true;if((a.y>point.y)!==(b.y>point.y)&&point.x<a.x+(point.y-a.y)/(b.y-a.y)*(b.x-a.x))result=!result}return result}
