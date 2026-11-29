import type { DocumentImage } from '../model/document-model'
import type { DrawingAffineGeometry } from '../../../domain/drawing-affine'
import { drawingAffineBounds, drawingAffineFrame, drawingAffineFromFrame, drawingAffinePoint, multiplyDrawingAffine, normalizeDrawingAffineGeometry } from '../../../domain/drawing-affine'
import type { DocumentImagePatch } from './document-image-model'

/** Source metadata is a migration proof; current geometry is typed author data. */
export function documentImageAuthorGeometry(image:DocumentImage,metadata?:Record<string,unknown>):DrawingAffineGeometry {
  if(image.drawingGeometry)return normalizeDrawingAffineGeometry(image.drawingGeometry)
  const source=metadata?.officeDocumentImageSource,legacy=metadata?.officeDocumentImageGeometry
  if(source&&typeof source==='object'&&!Array.isArray(source)&&Reflect.get(source,'version')===1&&legacy
    &&JSON.stringify(Reflect.get(source,'baseline'))===JSON.stringify(image))return normalizeDrawingAffineGeometry(legacy)
  const geometry=drawingAffineFromFrame({left:0,top:0,width:image.width,height:image.height},image.angle??0)
  if(image.flipX||image.flipY)geometry.matrix=multiplyDrawingAffine(geometry.matrix,{a:image.flipX?-1:1,b:0,c:0,d:image.flipY?-1:1,e:image.flipX?geometry.width:0,f:image.flipY?geometry.height:0})
  return geometry
}
export function documentImageWithGeometry(image:DocumentImage,geometry:DrawingAffineGeometry):DocumentImage {
  const valid=normalizeDrawingAffineGeometry(geometry),frame=drawingAffineFrame(valid),m=valid.matrix
  return {...image,width:frame.width,height:frame.height,angle:Math.atan2(m.b,m.a)*180/Math.PI,flipX:false,flipY:m.a*m.d-m.b*m.c<0,drawingGeometry:valid}
}
export function patchDocumentImageGeometry(image:DocumentImage,patch:DocumentImagePatch):DocumentImage {
  if(patch.drawingGeometry)return documentImageWithGeometry({...image,...patch},patch.drawingGeometry)
  if(!image.drawingGeometry)return {...image,...patch}
  const geometry=documentImageAuthorGeometry(image),frame=drawingAffineFrame(geometry),width=patch.width??frame.width,height=patch.height??frame.height,
    sx=width/frame.width*((patch.flipX??image.flipX)===image.flipX?1:-1),sy=height/frame.height*((patch.flipY??image.flipY)===image.flipY?1:-1),angle=((patch.angle??image.angle??0)-(image.angle??0))*Math.PI/180,
    cosine=Math.cos(angle),sine=Math.sin(angle),center=drawingAffinePoint(geometry.matrix,geometry.width/2,geometry.height/2),
    local=multiplyDrawingAffine(geometry.matrix,{a:sx,b:0,c:0,d:sy,e:geometry.width/2*(1-sx),f:geometry.height/2*(1-sy)}),
    matrix=multiplyDrawingAffine({a:cosine,b:sine,c:-sine,d:cosine,e:center.x-cosine*center.x+sine*center.y,f:center.y-sine*center.x-cosine*center.y},local)
  return {...image,...patch,drawingGeometry:normalizeDrawingAffineGeometry({...geometry,matrix})}
}
export function documentImageRelativeGeometry(geometry:DrawingAffineGeometry,width:number,height:number):DrawingAffineGeometry {
  const bounds=drawingAffineBounds(geometry),sx=width/Math.max(1e-7,bounds.width),sy=height/Math.max(1e-7,bounds.height)
  return {...geometry,matrix:multiplyDrawingAffine({a:sx,b:0,c:0,d:sy,e:-bounds.left*sx,f:-bounds.top*sy},geometry.matrix)}
}
