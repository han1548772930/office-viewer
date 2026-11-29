import type { SheetShapeData, SheetShapeEffects, SheetSmartArtData, SheetSmartArtInstruction } from '../../domain/sheet-shapes.ts'
import { resolveDrawingmlColor as color } from './drawingml-color-program.ts'

const number=(value:string|undefined,fallback=0)=>{const result=Number(value);return value===undefined||!Number.isFinite(result)?fallback:result}
const clamp=(value:number)=>Math.max(0,Math.min(1,value)),hex=(values:readonly number[])=>`#${values.map(value=>Math.round(clamp(value)*255).toString(16).padStart(2,'0')).join('')}`
const descendants=(node:SheetSmartArtInstruction|undefined):SheetSmartArtInstruction[]=>node?[node,...node.children.flatMap(descendants)]:[]
const child=(node:SheetSmartArtInstruction|undefined,name:string)=>node?.children.find(value=>value.operation===name)
function label(root:SheetSmartArtInstruction|undefined,name:string):SheetSmartArtInstruction|undefined{const labels=descendants(root).filter(value=>value.operation==='styleLbl');return labels.find(value=>value.attributes.name===name)??labels.find(value=>value.attributes.name==='node0')??labels[0]}
function listColor(root:SheetSmartArtInstruction|undefined,name:string,index:number,total:number,fallback:string){const list=child(root,name);if(!list?.children.length)return undefined;const values=list.children.filter(value=>/Clr$/.test(value.operation));if(!values.length)return undefined;const method=list.attributes.meth??'repeat';if(method==='span'&&values.length>1){const position=(total<=1?0:index/(total-1))*(values.length-1),left=Math.min(values.length-1,Math.floor(position)),right=Math.min(values.length-1,left+1),first=color(values[left],fallback),second=color(values[right],fallback),a=/^#([\da-f]{6})$/i.exec(first.color),b=/^#([\da-f]{6})$/i.exec(second.color);if(a&&b){const mix=position-left;return{color:hex([0,2,4].map(offset=>(parseInt(a[1]!.slice(offset,offset+2),16)*(1-mix)+parseInt(b[1]!.slice(offset,offset+2),16)*mix)/255)),opacity:first.opacity*(1-mix)+second.opacity*mix}}return color(values[method==='cycle'?index%values.length:Math.min(index,values.length-1)],fallback)}
export function resolveSheetSmartArtStyleProgram(data:SheetSmartArtData,labelName:string,index:number,total:number):Partial<SheetShapeData>{
  const quick=label(data.definitions?.quickStyle,labelName),colors=label(data.definitions?.colorStyle,labelName),style=child(quick,'style'),fill=listColor(colors,'fillClrLst',index,total,'#4472C4')??(child(style,'fillRef')?color(child(style,'fillRef'),'#4472C4'):undefined),line=listColor(colors,'linClrLst',index,total,fill?.color??'#4472C4')??(child(style,'lnRef')?color(child(style,'lnRef'),'#4472C4'):undefined),font=listColor(colors,'txFillClrLst',index,total,'#FFFFFF')??(child(style,'fontRef')?color(child(style,'fontRef'),'#FFFFFF'):undefined),result:Partial<SheetShapeData>={}
  if(fill)result.fill={kind:'solid',...fill}
  if(line)result.stroke={fill:{kind:'solid',...line},width:1.5}
  if(font)result.text={text:'',color:font.color}
  const instructions=descendants(quick),effects:SheetShapeEffects={}
  for(const instruction of instructions){const a=instruction.attributes,c=color(instruction,'#000000')
    if(instruction.operation==='outerShdw'||instruction.operation==='innerShdw')effects.shadow={kind:instruction.operation==='innerShdw'?'inner':'outer',color:c.color,opacity:c.opacity,blur:number(a.blurRad)/9525,distance:number(a.dist)/9525,angle:number(a.dir)/60000,...(a.sx?{scaleX:number(a.sx)/100000}:{}),...(a.sy?{scaleY:number(a.sy)/100000}:{})}
    else if(instruction.operation==='glow')effects.glow={color:c.color,opacity:c.opacity,radius:number(a.rad)/9525}
    else if(instruction.operation==='softEdge')effects.softEdge=number(a.rad)/9525
    else if(instruction.operation==='reflection')effects.reflection={blur:number(a.blurRad)/9525,distance:number(a.dist)/9525,direction:number(a.dir)/60000,startAlpha:number(a.stA,40000)/100000,endAlpha:number(a.endA)/100000,scaleY:number(a.sy,50000)/100000}
    else if(instruction.operation==='scene3d'){const camera=child(instruction,'camera'),light=child(instruction,'lightRig'),rotation=child(camera,'rot');effects.scene3d={camera:{preset:camera?.attributes.prst??'orthographicFront',...(camera?.attributes.fov?{fieldOfView:number(camera.attributes.fov)/60000}:{}),...(camera?.attributes.zoom?{zoom:number(camera.attributes.zoom)/100000}:{}),...(rotation?{rotation:{latitude:number(rotation.attributes.lat)/60000,longitude:number(rotation.attributes.lon)/60000,revolution:number(rotation.attributes.rev)/60000}}:{})},light:{preset:light?.attributes.rig??'balanced',direction:light?.attributes.dir??'tl'}}}
    else if(instruction.operation==='sp3d'){const top=child(instruction,'bevelT'),bottom=child(instruction,'bevelB'),bevel=(value:SheetSmartArtInstruction)=>({preset:value.attributes.prst??'circle',width:number(value.attributes.w)/9525,height:number(value.attributes.h)/9525});effects.shape3d={depth:number(a.extrusionH)/9525,z:number(a.z)/9525,material:a.prstMaterial??'warmMatte',...(top?{topBevel:bevel(top)}:{}),...(bottom?{bottomBevel:bevel(bottom)}:{})}}
  }
  if(Object.keys(effects).length)result.effects=effects
  return result
}
