import type { SheetShapeData, SheetShapeText, SheetSmartArtData, SheetSmartArtPresentationShape } from '../../domain/sheet-shapes.ts'
import { normalizeSheetShapeData, SheetShapeError } from './sheet-shape-model.ts'
import { evaluateSheetSmartArtProgram, type SmartArtProgramBox, type SmartArtProgramTrace } from './sheet-smart-art-program.ts'
import { layoutSheetSmartArtProgramGeometry } from './sheet-smart-art-layout-geometry.ts'
import { SHEET_SHAPE_PRESET_GEOMETRY, sheetShapeGeometry } from './sheet-shape-geometry.ts'
import { editSheetShapeText } from './sheet-shape-text-edit.ts'
import { sheetSmartArtStableId } from './sheet-smart-art-id.ts'
import { reframeSheetSmartArtTextGeometry, sheetSmartArtFrameGeometry } from './sheet-smart-art-presentation.ts'
import { drawingAffinePoint, invertDrawingAffine } from '../../domain/drawing-affine.ts'

const copy = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
const palette = ['#156082', '#0F9ED5', '#196B24', '#E97132', '#A02B93', '#0B3041']
const rectCenter = (shape: SheetSmartArtPresentationShape) => ({ x: shape.geometry.left + shape.geometry.width / 2, y: shape.geometry.top + shape.geometry.height / 2 })
function shapeText(data: SheetSmartArtData, ids: readonly string[], previous?: SheetShapeText,userId='local-user'): SheetShapeText | undefined {
  if (!ids.length) return previous
  const nodeText = data.nodes[ids[0]!]!.text, next = ids.map(id => data.nodes[id]!.text.text).join('\n'), text = previous ? editSheetShapeText(previous, next,userId) : ids.length === 1 ? copy(nodeText) : { ...copy(nodeText), text: next, runs: undefined, document: undefined }
  return { ...text, color: nodeText.color ?? text.color ?? '#FFFFFF', align: nodeText.align ?? text.align ?? 'center', verticalAlign: nodeText.verticalAlign ?? text.verticalAlign ?? 'middle', autoFit: 'shrink' }
}
export function reflowSheetSmartArtProgram(data: SheetSmartArtData, preserveStyles = true,userId='local-user'): { data: SheetSmartArtData; trace: SmartArtProgramTrace } | undefined {
  const graph = evaluateSheetSmartArtProgram(data); if (!graph) return
  const { bounds, metrics } = layoutSheetSmartArtProgramGeometry(graph.root, data.viewport), result: Record<string, SheetSmartArtPresentationShape> = {}, order: string[] = [], old = new Map<string, SheetSmartArtPresentationShape[]>(), used = new Map<string, number>(), boxes = new Map<string, SmartArtProgramBox>()
  const mirror = data.direction === 'rtl' && !graph.trace.directionHandled
  for (const shape of Object.values(data.presentationShapes)) { const key = `${shape.name ?? ''}|${shape.role}|${shape.dataNodeIds.join('|')}`; old.set(key, [...old.get(key) ?? [], shape]) }
  function visit(box: SmartArtProgramBox): void {
    const programShape = box.shape, type = programShape?.attributes.type, hidden = programShape?.attributes.hideGeom === '1', picture = programShape?.attributes.blipPhldr === '1', connector = box.algorithm.type === 'conn' || type === 'conn', textOnly = hidden || box.algorithm.type === 'tx' && (!type || type === 'conn'),
      role: SheetSmartArtPresentationShape['role'] = connector && !hidden ? 'connector' : textOnly ? 'text' : picture ? 'image' : box.nodeIds.length ? 'node' : 'decoration'
    if (programShape && (type || hidden || picture) && (!hidden || box.nodeIds.length)) {
      if (type && type !== 'conn' && type!=='none' && !Object.hasOwn(SHEET_SHAPE_PRESET_GEOMETRY, type)) throw new SheetShapeError('SHEET_SHAPE_SMARTART_PRESET', `SmartArt布局引用未知几何：${type}。`)
      const key = `${box.name}|${role}|${box.nodeIds.join('|')}`, occurrence = used.get(key) ?? 0, previous = old.get(key)?.[occurrence], id = previous?.id ?? sheetSmartArtStableId('program', box.name, box.point.id, String(occurrence)), frame = bounds.get(box)!,
        geometry = { ...frame, width: Math.max(.001, frame.width), height: Math.max(.001, frame.height), ...(programShape.attributes.rot ? { rotation: Number(programShape.attributes.rot) + (frame.rotation ?? 0) } : {}) },
        canonicalPreset = connector ? 'straightConnector1' : type==='none'?'none':type && Object.hasOwn(SHEET_SHAPE_PRESET_GEOMETRY, type) ? type : 'rect', definition = SHEET_SHAPE_PRESET_GEOMETRY[canonicalPreset], adjustments: Record<string, number> = {}
      used.set(key, occurrence + 1)
      for (const adjustment of programShape.children.flatMap(child => child.operation === 'adjLst' ? child.children : [])) {
        const index = Number(adjustment.attributes.idx) - 1, guide = definition?.adjustments[index], value = Number(adjustment.attributes.val)
        if (guide && Number.isFinite(value)) adjustments[guide.name] = /ang/i.test(guide.name) || /\b(?:cd|[0-9]+cd)/.test(guide.formula) ? value * 60000 : value * 100000
      }
      const base: SheetShapeData = preserveStyles && previous ? copy(previous.data) : { version: 1, fill: { kind: textOnly || connector ? 'none' : 'solid', ...(textOnly || connector ? {} : { color: palette[order.length % palette.length] }) }, stroke: { fill: connector ? { kind: 'solid', color: '#156082' } : { kind: 'none' }, width: connector ? 2 : 0 } },
        text = shapeText(data, box.nodeIds, base.text,userId), measure = metrics.get(box) ?? {}
      const pointData=data.topology?.points[box.point.id]?.data
      if(pointData&&!previous)Object.assign(base,copy(pointData))
      if (text && (!connector || hidden)) {
        base.text = text
        if (data.nodes[box.nodeIds[0] ?? '']?.fontSizeMode !== 'manual' && measure.primFontSz !== undefined) { const desired=Math.max(1,measure.primFontSz),authored=Math.max(base.text.fontSize??14,...base.text.runs?.map(run=>run.fontSize??base.text!.fontSize??14)??[]);base.text.fontSize=desired;if(base.text.document||base.text.runs)base.text.fontScale=Math.min(100000,desired/authored*100000) }
        const pad = { left: measure.lMarg ?? text.padding?.left ?? 3, top: measure.tMarg ?? text.padding?.top ?? 3, right: measure.rMarg ?? text.padding?.right ?? 3, bottom: measure.bMarg ?? text.padding?.bottom ?? 3 }; base.text.padding = pad
        const align = box.algorithm.parameters.parTxLTRAlign, anchor = box.algorithm.parameters.txAnchorVert
        if (align) base.text.align = align === 'ctr' ? 'center' : align === 'r' ? 'right' : 'left'
        if (anchor) base.text.verticalAlign = anchor === 't' ? 'top' : anchor === 'b' ? 'bottom' : 'middle'
      }
      let paragraphIndex = 0
      const textGeometry = preserveStyles && previous ? reframeSheetSmartArtTextGeometry(previous, geometry) : undefined
      result[id] = { id, name: box.name, role, dataNodeIds: [...box.nodeIds], source: preserveStyles && previous ? copy(previous.source) : { preset: canonicalPreset, ...(Object.keys(adjustments).length ? { adjustments } : {}) }, geometry,
        ...(textGeometry ? { textGeometry } : {}), ...(preserveStyles && previous?.textBodyPadding ? { textBodyPadding: copy(previous.textBodyPadding) } : {}),
        data: base, ...(text && box.nodeIds.length ? { textSource: 'dataNode', textBindings: box.nodeIds.flatMap(nodeId => data.nodes[nodeId]!.text.text.split('\n').map(() => ({ nodeId, paragraphIndex: paragraphIndex++ }))) } : {}) }
      boxes.set(id, box); order.push(id)
    }
    for (const child of box.children) visit(child)
  }
  visit(graph.root)
  order.sort((first,second)=>{const a=boxes.get(first)!,b=boxes.get(second)!;return a.order+Number(a.shape?.attributes.zOrderOff??0)-b.order-Number(b.shape?.attributes.zOrderOff??0)})
  const owners = (nodeId?: string,name?:string) => order.map(id => result[id]!).find(shape => (!name||shape.name===name)&&(nodeId?shape.dataNodeIds.includes(nodeId)||boxes.get(shape.id)?.point.id===nodeId:!!name)&&(shape.role === 'node' || shape.role === 'image'))
  for (const id of order) {
    const shape = result[id]!, box = boxes.get(id)!, point = box.point
    if (shape.role !== 'connector') continue
    const parameters = box.algorithm.parameters,source = owners(point.sourceId??box.nodeIds[0],parameters.srcNode), target = owners(point.targetId??box.nodeIds[1],parameters.dstNode), start = source ? rectCenter(source) : { x: shape.geometry.left, y: shape.geometry.top }, end = target ? rectCenter(target) : { x: shape.geometry.left + shape.geometry.width, y: shape.geometry.top + shape.geometry.height },frame=sheetSmartArtFrameGeometry(shape.geometry),
      local = (point: { x: number; y: number }) => drawingAffinePoint(invertDrawingAffine(frame.matrix),point.x,point.y), middle=(start.x+end.x)/2,route = ['bend','longCurve','curve'].includes(parameters.connRout??'') ? [local({x:middle,y:start.y}),local({x:middle,y:end.y})] : undefined
    const endpoint=(target:SheetSmartArtPresentationShape|undefined,point:{x:number;y:number},name:string|undefined)=>{
      const fallback=local(point);if(!target)return fallback
      const geometry=sheetSmartArtFrameGeometry(target.geometry),sites=sheetShapeGeometry({id:target.id,source:target.source.geometry?{kind:'custom',geometry:target.source.geometry,...(target.source.adjustments?{adjustments:target.source.adjustments}:{})}:{kind:'preset',preset:target.source.preset,...(target.source.adjustments?{adjustments:target.source.adjustments}:{})},geometry})?.connections??[]
      if(!sites.length)return fallback
      const anchor=name&&name!=='auto'?drawingAffinePoint(geometry.matrix,/l/i.test(name)?0:/r/i.test(name)?geometry.width:geometry.width/2,/t/i.test(name)?0:/b/i.test(name)?geometry.height:geometry.height/2):point,nearest=sites.map((site,index)=>({index,world:drawingAffinePoint(geometry.matrix,site.x,site.y)})).sort((a,b)=>Math.hypot(a.world.x-anchor.x,a.world.y-anchor.y)-Math.hypot(b.world.x-anchor.x,b.world.y-anchor.y))[0]!
      return{...local(nearest.world),shapeId:target.id,connectionIndex:nearest.index}
    }
    if (source) shape.sourceId = source.id; if (target) shape.targetId = target.id
    shape.data.connector = { start: endpoint(source,start,parameters.begPts), end: endpoint(target,end,parameters.endPts), ...(route ? { route } : {}), routing: /curve/i.test(parameters.connRout??'') ? 'curved' : route ? 'orthogonal' : 'straight', ...(parameters.endSty === 'arr' ? { endArrow: { kind: 'triangle' } } : {}), ...(parameters.begSty === 'arr' ? { startArrow: { kind: 'triangle' } } : {}) }
    if (mirror) {
      shape.data.connector.start.x = shape.geometry.width - shape.data.connector.start.x; shape.data.connector.end.x = shape.geometry.width - shape.data.connector.end.x
      if (shape.data.connector.route) shape.data.connector.route = shape.data.connector.route.map(point => ({ x: shape.geometry.width - point.x, y: point.y }))
    }
  }
  if (mirror) for (const shape of Object.values(result)) { shape.geometry.left = data.viewport.width - shape.geometry.left - shape.geometry.width; if (shape.geometry.rotation) shape.geometry.rotation = -shape.geometry.rotation }
  return { data: normalizeSheetShapeData(copy({ version: 1, smartArt: { ...data, presentationOrder: order, presentationShapes: result, structureDirty: false } })).smartArt!, trace: graph.trace }
}
