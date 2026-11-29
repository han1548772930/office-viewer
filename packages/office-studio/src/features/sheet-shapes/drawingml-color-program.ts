import type { SheetSmartArtInstruction } from '../../domain/sheet-shapes.ts'

export interface DrawingmlColor {color:string;opacity:number}
export const DRAWINGML_DEFAULT_SCHEME:Readonly<Record<string,string>>={dk1:'#000000',lt1:'#FFFFFF',dk2:'#44546A',lt2:'#E7E6E6',accent1:'#4472C4',accent2:'#ED7D31',accent3:'#A5A5A5',accent4:'#FFC000',accent5:'#5B9BD5',accent6:'#70AD47',hlink:'#0563C1',folHlink:'#954F72',tx1:'#000000',tx2:'#44546A',bg1:'#FFFFFF',bg2:'#E7E6E6'}
const clamp=(value:number)=>Math.max(0,Math.min(1,value)),wrap=(value:number)=>(value%1+1)%1,numeric=(value:string|undefined,fallback=0)=>{const result=Number(value);return value===undefined||!Number.isFinite(result)?fallback:result}
const hex=(values:readonly number[])=>`#${values.map(value=>Math.round(clamp(value)*255).toString(16).padStart(2,'0')).join('')}`
function hsl(rgb:readonly number[]):number[]{const r=rgb[0]!,g=rgb[1]!,b=rgb[2]!,max=Math.max(r,g,b),min=Math.min(r,g,b),delta=max-min,l=(max+min)/2;if(delta===0)return[0,0,l];const s=delta/(1-Math.abs(2*l-1)),h=max===r?((g-b)/delta)%6:max===g?(b-r)/delta+2:(r-g)/delta+4;return[wrap(h/6),s,l]}
function rgb(hsl:readonly number[]):number[]{const h=wrap(hsl[0]!)*6,s=clamp(hsl[1]!),l=clamp(hsl[2]!),c=(1-Math.abs(2*l-1))*s,x=c*(1-Math.abs(h%2-1)),m=l-c/2,channels=h<1?[c,x,0]:h<2?[x,c,0]:h<3?[0,c,x]:h<4?[0,x,c]:h<5?[x,0,c]:[c,0,x];return channels.map(value=>value+m)}
const gamma=(value:number)=>value<=.0031308?value*12.92:1.055*Math.pow(value,1/2.4)-.055
const inverseGamma=(value:number)=>value<=.04045?value/12.92:Math.pow((value+.055)/1.055,2.4)
function sourceColor(node:SheetSmartArtInstruction,fallback:string,scheme:Readonly<Record<string,string>>):string{
  const a=node.attributes,value=a.val??''
  if(node.operation==='srgbClr')return`#${value}`
  if(node.operation==='schemeClr')return scheme[value]??fallback
  if(node.operation==='sysClr')return a.lastClr?`#${a.lastClr}`:fallback
  if(node.operation==='scrgbClr')return hex([numeric(a.r),numeric(a.g),numeric(a.b)].map(value=>gamma(clamp(value/100000))))
  if(node.operation==='hslClr')return hex(rgb([numeric(a.hue)/(60000*360),numeric(a.sat)/100000,numeric(a.lum)/100000]))
  return value||fallback
}
/** Ordered DrawingML color transforms. Tint's percentage retains that amount
 * of the original color; luminance/saturation operate in HSL, not RGB channels. */
export function resolveDrawingmlColor(node:SheetSmartArtInstruction|undefined,fallback:string,scheme:Readonly<Record<string,string>>=DRAWINGML_DEFAULT_SCHEME):DrawingmlColor{
  if(!node)return{color:fallback,opacity:1}
  const find=(value:SheetSmartArtInstruction):SheetSmartArtInstruction|undefined=>/^(?:srgbClr|schemeClr|sysClr|prstClr|scrgbClr|hslClr)$/.test(value.operation)?value:value.children.map(find).find(Boolean),source=find(node)
  if(!source)return{color:fallback,opacity:1}
  const base=sourceColor(source,fallback,scheme),match=/^#([\da-f]{6})$/i.exec(base);let channels=match?[0,2,4].map(offset=>parseInt(match[1]!.slice(offset,offset+2),16)/255):undefined,opacity=1
  for(const transform of source.children){const op=transform.operation,amount=numeric(transform.attributes.val)/100000
    if(op==='alpha'){opacity=amount;continue}if(op==='alphaMod'){opacity*=amount;continue}if(op==='alphaOff'){opacity+=amount;continue}if(!channels)continue
    if(/^(?:hue|sat|lum)(?:Mod|Off)?$/.test(op)||op==='comp'){const values=hsl(channels),index=op.startsWith('hue')||op==='comp'?0:op.startsWith('sat')?1:2;if(op==='comp')values[0]=wrap(values[0]!+.5);else if(op==='hue')values[0]=numeric(transform.attributes.val)/(60000*360);else if(op==='hueOff')values[0]=wrap(values[0]!+numeric(transform.attributes.val)/(60000*360));else values[index]=op.endsWith('Mod')?values[index]!*amount:op.endsWith('Off')?values[index]!+amount:amount;channels=rgb(values);continue}
    if(op==='gray'){const gray=.2126*channels[0]!+.7152*channels[1]!+.0722*channels[2]!;channels=[gray,gray,gray];continue}
    channels=channels.map((value,index)=>{if(op==='tint')return value*amount+1-amount;if(op==='shade')return value*amount;if(op==='inv')return 1-value;if(op==='gamma')return gamma(value);if(op==='invGamma')return inverseGamma(value);const prefix=index===0?'red':index===1?'green':'blue';return op===prefix?amount:op===`${prefix}Mod`?value*amount:op===`${prefix}Off`?value+amount:value}).map(clamp)
  }
  return{color:channels?hex(channels):base,opacity:clamp(opacity)}
}
